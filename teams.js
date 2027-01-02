/**
 * ============================================================================
 * INTERAKTIVNÍ MODUL MICROSOFT TEAMS 2.1 (DARK MODE) – teams.js
 * ============================================================================
 * Věrná simulace dle referenčních obrazovek 01–16 + vložený OneDrive.
 */

window.SandboxModules = window.SandboxModules || {};

(function () {
    "use strict";

    const ASSET_VERSION = 20;

    function ensureStylesheet(id, href) {
        if (document.getElementById(id)) return;
        const link = document.createElement("link");
        link.rel = "stylesheet";
        link.href = href;
        link.id = id;
        document.head.appendChild(link);
    }

    function escapeHtml(str) {
        return String(str == null ? "" : str)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function normalizeReactions(r) {
        if (!r) return [];
        if (Array.isArray(r)) {
            return r
                .map((item) => {
                    if (typeof item === "string") {
                        const m = item.trim().match(/^(\S+)\s*(\d+)?$/);
                        return m ? { emoji: m[1], count: Number(m[2] || 1) } : null;
                    }
                    if (item && typeof item === "object" && item.emoji) {
                        return { emoji: String(item.emoji), count: Math.max(1, Number(item.count || 1)) };
                    }
                    return null;
                })
                .filter(Boolean);
        }
        if (typeof r === "string") {
            const parts = r.trim().split(/\s{2,}|,\s*/);
            return parts
                .map((p) => {
                    const m = p.trim().match(/^(\S+)\s*(\d+)?$/);
                    return m ? { emoji: m[1], count: Number(m[2] || 1) } : null;
                })
                .filter(Boolean);
        }
        if (typeof r === "object" && r.emoji) {
            return [{ emoji: String(r.emoji), count: Math.max(1, Number(r.count || 1)) }];
        }
        return [];
    }

    function formatMessageText(raw) {
        let s = escapeHtml(raw);
        s = s.replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>");
        s = s.replace(/__([^_]+)__/g, "<u>$1</u>");
        s = s.replace(/~~([^~]+)~~/g, "<s>$1</s>");
        s = s.replace(/\*([^*]+)\*/g, "<i>$1</i>");
        s = s.replace(/`([^`]+)`/g, "<code>$1</code>");
        s = s.replace(/^&gt;\s?(.+)$/gm, "<blockquote>$1</blockquote>");
        s = s.replace(/(^|\s)(@[A-ZÁČĎÉĚÍŇÓŘŠŤÚŮÝŽa-záčďéěíňóřšťúůýž]+)/g, '$1<span class="tm-mention">$2</span>');
        s = s.replace(/\n/g, "<br>");
        return s;
    }

    function highlightMatch(text, query) {
        const safe = escapeHtml(text);
        const q = String(query || "").trim();
        if (!q) return safe;
        const escQ = q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        try {
            return safe.replace(new RegExp("(" + escQ + ")", "gi"), '<mark class="tm-search-mark">$1</mark>');
        } catch (err) {
            return safe;
        }
    }

    function getInitials(name) {
        return String(name || "?")
            .replace(/\(.*?\)/g, "")
            .trim()
            .split(/\s+/)
            .map((w) => w[0] || "")
            .join("")
            .toUpperCase()
            .slice(0, 2) || "U";
    }

    function formatMmSs(totalSec) {
        const sec = Math.max(0, Math.floor(Number(totalSec || 0)));
        const m = String(Math.floor(sec / 60)).padStart(2, "0");
        const s = String(sec % 60).padStart(2, "0");
        return m + ":" + s;
    }

    function svg(pathHtml, size) {
        const px = size || 16;
        return '<span class="tm-svg" aria-hidden="true"><svg width="' + px + '" height="' + px + '" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">' + pathHtml + "</svg></span>";
    }

    const ICONS = {
        panel: () => svg('<rect x="3" y="4" width="18" height="16" rx="2"/><line x1="9" y1="4" x2="9" y2="20"/>', 16),
        chevLeft: () => svg('<polyline points="15 18 9 12 15 6"/>', 16),
        chevRight: () => svg('<polyline points="9 18 15 12 9 6"/>', 16),
        chevDown: () => svg('<polyline points="6 9 12 15 18 9"/>', 12),
        search: () => svg('<circle cx="11" cy="11" r="7"/><line x1="20" y1="20" x2="16.2" y2="16.2"/>', 15),
        dots: () => svg('<circle cx="5" cy="12" r="1.5" fill="currentColor" stroke="none"/><circle cx="12" cy="12" r="1.5" fill="currentColor" stroke="none"/><circle cx="19" cy="12" r="1.5" fill="currentColor" stroke="none"/>', 16),
        bell: () => svg('<path d="M18 8a6 6 0 0 0-12 0c0 7-3 9-3 9h18s-3-2-3-9"/><path d="M13.73 21a2 2 0 0 1-3.46 0"/>', 18),
        bellSm: () => svg('<path d="M18 8a6 6 0 0 0-12 0c0 7-3 9-3 9h18s-3-2-3-9"/><path d="M13.73 21a2 2 0 0 1-3.46 0"/>', 14),
        bellOff: () => svg('<path d="M13.73 21a2 2 0 0 1-3.46 0"/><path d="M18.63 13A17.89 17.89 0 0 1 18 8"/><path d="M6.26 6.26A5.86 5.86 0 0 0 6 8c0 7-3 9-3 9h14"/><path d="M18 8a6 6 0 0 0-9.33-5"/><line x1="1" y1="1" x2="23" y2="23"/>', 14),
        chat: () => svg('<path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1.1-4.6A8 8 0 1 1 21 12z"/>', 18),
        chatSm: () => svg('<path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1.1-4.6A8 8 0 1 1 21 12z"/>', 15),
        calendar: () => svg('<rect x="3" y="4" width="18" height="17" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>', 18),
        phone: () => svg('<path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.8 19.8 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.8 19.8 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.8 12.8 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.8 12.8 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"/>', 18),
        phoneOff: () => svg('<path d="M10.68 13.31a16 16 0 0 0 3.41 2.6l1.27-1.27a2 2 0 0 1 2.11-.45 12.8 12.8 0 0 0 2.81.7 2 2 0 0 1 1.72 2v3a2 2 0 0 1-2.18 2 19.8 19.8 0 0 1-8.63-3.07"/><path d="M22 2L2 22"/><path d="M6.34 6.34A19.5 19.5 0 0 0 2.11 4.11a2 2 0 0 0-2 2.18"/>', 15),
        cloud: () => svg('<path d="M18 10h-1.26A8 8 0 1 0 9 20h9a5 5 0 0 0 0-10z"/>', 18),
        loop: () => svg('<path d="M7 17a5 5 0 1 1 5-5v5"/><path d="M17 7a5 5 0 1 1-5 5V7"/>', 18),
        planner: () => svg('<rect x="3" y="4" width="5" height="16" rx="1"/><rect x="10" y="4" width="5" height="11" rx="1"/><rect x="17" y="4" width="4" height="7" rx="1"/>', 18),
        appsPlus: () => svg('<rect x="4" y="4" width="16" height="16" rx="3"/><line x1="12" y1="8" x2="12" y2="16"/><line x1="8" y1="12" x2="16" y2="12"/>', 18),
        compose: () => svg('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/>', 15),
        bookmark: () => svg('<path d="M19 21l-7-5-7 5V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z"/>', 14),
        pin: () => svg('<line x1="12" y1="17" x2="12" y2="22"/><path d="M5 17h14v-1.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V6h1a2 2 0 0 0 0-4H8a2 2 0 0 0 0 4h1v4.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24Z"/>', 14),
        video: () => svg('<polygon points="23 7 16 12 23 17 23 7"/><rect x="1" y="5" width="15" height="14" rx="2"/>', 16),
        videoOff: () => svg('<path d="M16 16v1a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h2m5.66 0H14a2 2 0 0 1 2 2v3.34l1 1L23 7v10"/><line x1="1" y1="1" x2="23" y2="23"/>', 16),
        mic: () => svg('<path d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z"/><path d="M19 10v2a7 7 0 0 1-14 0v-2"/><line x1="12" y1="19" x2="12" y2="23"/>', 16),
        micOff: () => svg('<line x1="1" y1="1" x2="23" y2="23"/><path d="M9 9v3a3 3 0 0 0 5.12 2.12M15 9.34V4a3 3 0 0 0-5.94-.6"/><path d="M17 16.95A7 7 0 0 1 5 12v-2m14 0v2a7 7 0 0 1-.11 1.23"/><line x1="12" y1="19" x2="12" y2="23"/>', 16),
        share: () => svg('<rect x="3" y="4" width="18" height="14" rx="2"/><polyline points="8 11 12 7 16 11"/><line x1="12" y1="7" x2="12" y2="15"/>', 16),
        hand: () => svg('<path d="M18 11V6a2 2 0 0 0-4 0"/><path d="M14 10V4a2 2 0 0 0-4 0v2"/><path d="M10 10.5V6a2 2 0 0 0-4 0v8"/><path d="M18 8a2 2 0 1 1 4 0v6a8 8 0 0 1-8 8h-2c-2.8 0-4.5-.86-5.99-2.34l-3.6-3.6a2 2 0 0 1 2.83-2.82L7 15"/>', 16),
        smile: () => svg('<circle cx="12" cy="12" r="9"/><path d="M8 14s1.5 2 4 2 4-2 4-2"/><line x1="9" y1="9" x2="9.01" y2="9"/><line x1="15" y1="9" x2="15.01" y2="9"/>', 16),
        people: () => svg('<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>', 16),
        shield: () => svg('<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>', 16),
        shieldCheck: () => svg('<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><polyline points="9 12 11 14 15 10"/>', 15),
        attach: () => svg('<path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/>', 16),
        send: () => svg('<line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/>', 15),
        format: () => svg('<path d="M4 18L9 6l5 12"/><line x1="6" y1="14" x2="12" y2="14"/><path d="M16 12l4-4 2 2-4 4h-2v-2z"/>', 16),
        reply: () => svg('<polyline points="9 14 4 9 9 4"/><path d="M20 20v-7a4 4 0 0 0-4-4H4"/>', 14),
        link: () => svg('<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>', 14),
        trash: () => svg('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/><path d="M10 11v6"/><path d="M14 11v6"/>', 14),
        edit: () => svg('<path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.1 2.1 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>', 14),
        close: () => svg('<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>', 15),
        plus: () => svg('<line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/>', 14),
        check: () => svg('<polyline points="20 6 9 17 4 12"/>', 13),
        checkDouble: () => svg('<polyline points="1 13 5 17 13 7"/><polyline points="8 13 12 17 20 7"/>', 13),
        star: () => svg('<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>', 14),
        openWin: () => svg('<path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/><polyline points="15 3 21 3 21 9"/><line x1="10" y1="14" x2="21" y2="3"/>', 14),
        eyeOff: () => svg('<path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94"/><line x1="1" y1="1" x2="23" y2="23"/>', 14),
        home: () => svg('<path d="M3 10.5L12 3l9 7.5"/><path d="M5 10v10h14V10"/>', 13),
        office: () => svg('<rect x="4" y="3" width="16" height="18" rx="1"/><line x1="9" y1="7" x2="10" y2="7"/><line x1="14" y1="7" x2="15" y2="7"/><line x1="9" y1="12" x2="10" y2="12"/><line x1="14" y1="12" x2="15" y2="12"/><path d="M10 21v-4h4v4"/>', 13),
        play: () => svg('<polygon points="7 4 20 12 7 20 7 4" fill="currentColor" stroke="none"/>', 14),
        record: () => svg('<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="4" fill="currentColor"/>', 18),
        transcript: () => svg('<path d="M4 6h16M4 12h10M4 18h14"/>', 18),
        timer: () => svg('<circle cx="12" cy="13" r="8"/><path d="M12 9v4l2 2M9 2h6"/>', 18),
        notes: () => svg('<rect x="4" y="3" width="16" height="18" rx="2"/><line x1="8" y1="8" x2="16" y2="8"/><line x1="8" y1="12" x2="16" y2="12"/><line x1="8" y1="16" x2="12" y2="16"/>', 18),
        captions: () => svg('<rect x="2" y="5" width="20" height="14" rx="2"/><path d="M10 10a2 2 0 1 0 0 4M17 10a2 2 0 1 0 0 4"/>', 18),
        rooms: () => svg('<rect x="3" y="3" width="8" height="8" rx="1"/><rect x="13" y="3" width="8" height="8" rx="1"/><rect x="3" y="13" width="8" height="8" rx="1"/><rect x="13" y="13" width="8" height="8" rx="1"/>', 18),
        settings: () => svg('<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9c.26.6.85 1 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/>', 14),
        copilot: () => '<span class="tm-svg" aria-hidden="true"><svg width="18" height="18" viewBox="0 0 24 24"><defs><linearGradient id="tmCp1" x1="2" y1="20" x2="18" y2="4" gradientUnits="userSpaceOnUse"><stop stop-color="#0EA5E9"/><stop offset="1" stop-color="#34D399"/></linearGradient><linearGradient id="tmCp2" x1="22" y1="4" x2="6" y2="20" gradientUnits="userSpaceOnUse"><stop stop-color="#F59E0B"/><stop offset="0.5" stop-color="#EC4899"/><stop offset="1" stop-color="#7C3AED"/></linearGradient></defs><path d="M4 18C2 12 6 4 13 4h4c-4 0-7 4-8 9s-3 7-5 5z" fill="url(#tmCp1)"/><path d="M20 6c2 6-2 14-9 14H7c4 0 7-4 8-9s3-7 5-5z" fill="url(#tmCp2)"/></svg></span>',
        teamsLogo: () => '<span class="tm-svg" aria-hidden="true"><svg width="36" height="36" viewBox="0 0 48 48"><circle cx="35" cy="14" r="5" fill="#7B83EB"/><path d="M28 22h11a3 3 0 0 1 3 3v5c0 4-3 7-7 7h-2z" fill="#7B83EB"/><circle cx="24" cy="11" r="6" fill="#5059C9"/><path d="M14 21h18a3 3 0 0 1 3 3v7c0 6-5 11-12 11S11 37 11 31z" fill="#5059C9"/><rect x="4" y="13" width="21" height="21" rx="4" fill="#4B53BC"/><path d="M9.5 19h10v2.6h-3.6V29h-2.8v-7.4H9.5z" fill="#fff"/></svg></span>',
        file: () => svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>', 14),
        mailUnread: () => svg('<rect x="2" y="4" width="20" height="16" rx="2"/><polyline points="22 6 12 13 2 6"/>', 14),
        workflow: () => svg('<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>', 14),
        cameraPreview: () => '<svg viewBox="0 0 380 210" width="100%" height="100%" preserveAspectRatio="xMidYMid slice" aria-hidden="true"><defs><linearGradient id="skyG" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="#5e87b5"/><stop offset="65%" stop-color="#b7d2e8"/><stop offset="100%" stop-color="#e9dfc7"/></linearGradient></defs><rect width="380" height="210" fill="url(#skyG)"/><rect x="18" y="24" width="76" height="90" fill="#d9cbb8" opacity="0.55"/><rect x="115" y="10" width="54" height="104" fill="#c2b4a0" opacity="0.5"/><rect x="220" y="34" width="60" height="80" fill="#b4c2cc" opacity="0.55"/><rect x="300" y="18" width="64" height="96" fill="#d1c3af" opacity="0.55"/><path d="M0 112 Q95 92 190 110 T380 104 L380 155 L0 155 Z" fill="#5e7f4f"/><path d="M0 125 Q70 112 160 126 T380 120 L380 160 L0 160 Z" fill="#7c8f47"/><rect x="0" y="0" width="18" height="210" fill="#4f433a"/><rect x="182" y="0" width="16" height="210" fill="#4f433a"/><rect x="362" y="0" width="18" height="210" fill="#4f433a"/><rect x="0" y="150" width="380" height="60" fill="#594a3f"/><rect x="30" y="138" width="135" height="26" rx="6" fill="#ded5c6"/><rect x="215" y="138" width="135" height="26" rx="6" fill="#c9beae"/><rect x="46" y="118" width="36" height="30" rx="6" fill="#8b7d6b"/><rect x="296" y="120" width="38" height="28" rx="6" fill="#6f7a88"/></svg>'
    };

    const APP_CATALOG = [
        { id: "onedrive", name: "OneDrive", color: "#0078d4", badge: "O" },
        { id: "onenote", name: "OneNote", color: "#7719aa", badge: "N" },
        { id: "shifts", name: "Směny", color: "#464eb8", badge: "S" },
        { id: "dynamics", name: "Dynamics 365", color: "#002050", badge: "D" },
        { id: "help", name: "Nápověda", color: "#384b66", badge: "?" },
        { id: "approvals", name: "Schválení", color: "#0078d4", badge: "✓" },
        { id: "workflows", name: "Pracovní postupy", color: "#0066ff", badge: "⚡" },
        { id: "updates", name: "Aktualizace", color: "#5b5fc7", badge: "U" },
        { id: "sharepoint", name: "SharePoint", color: "#038387", badge: "SP" },
        { id: "engage", name: "Engage", color: "#0078d4", badge: "E" },
        { id: "powerbi", name: "Power BI", color: "#c9a400", badge: "BI" }
    ];

    const PRESENCE_OPTIONS = [
        { id: "available", label: "K dispozici" },
        { id: "busy", label: "Zaneprázdněn(a)" },
        { id: "dnd", label: "Nerušit" },
        { id: "away", label: "Hned jsem zpět" },
        { id: "offline", label: "Zobrazit jako offline" }
    ];

    const SLIDES_DATA = [
        { title: "Digitální minimum 2026 – Přehled", body: "Klíčové dovednosti v Microsoft 365: Teams, OneDrive, Outlook, Copilot a Planner." },
        { title: "Efektivní spolupráce v Teams", body: "Pravidla pro kanály, vlákna, reakce, připnuté zprávy a nastavení oznámení." },
        { title: "Další kroky a akční plán", body: "Nasdílejte odkaz na dokument z OneDrive místo přílohy a naplánujte kontrolu Q2." }
    ];

    window.SandboxModules.teams = {
        state: null,
        container: null,
        callbacks: null,
        mission: null,
        _meetingTimer: null,
        _keydownHandler: null,
        _burstTimer: null,
        _createdEmbedCss: false,

        init(container, mission, callbacks) {
            this.destroy();

            // Pokud byl Teams spuštěn přes OneDrive plochu Windows 11 (bez app.js teams.css), načteme dočasný styl
            if (!document.getElementById("dynamic-css-teams")) {
                ensureStylesheet("dynamic-css-teams-embed", "teams.css?v=" + ASSET_VERSION);
                this._createdEmbedCss = true;
            }

            this.container = container;
            this.callbacks = callbacks || { onAction: () => {}, onMistake: () => {}, onInfo: () => {} };
            this.mission = mission || null;

            const autoActiveMeeting = ["m_teams_10", "m_teams_11", "m_teams_12", "m_teams_14"].includes(mission?.id);

            let initialType = "channel";
            let initialId = "ch_teams";
            if (mission?.id === "m_teams_7") {
                initialType = "channel";
                initialId = "ch_projekty_obecne";
            } else if (["m_teams_4", "m_teams_5", "m_teams_8"].includes(mission?.id)) {
                initialType = "chat";
                initialId = "chat_hrs";
            }

            this.state = {
                activeRail: "chat", // 'activity' | 'chat' | 'calendar' | 'calls' | 'onedrive' | 'loop' | 'planner'
                paneCollapsed: false,
                navHistory: [{ rail: "chat", type: initialType, id: initialId }],
                navIndex: 0,
                chatFilter: "all", // 'all' | 'unread' | 'channels' | 'chats'
                selectedItemType: initialType,
                selectedItemId: initialId,
                selectedActivityId: "act1",
                activityFilter: "all", // 'all' | 'unread' | 'mentions' | 'tags' | 'reactions'
                presence: "available",
                presenceOpen: false,
                settingsOpen: false,
                appsFlyoutOpen: false,
                appsFlyoutMode: "more", // 'more' | 'apps'
                appSearchQuery: "",
                pinnedApps: [],
                composerExpanded: false,
                channelComposerOpen: false,
                composerSubject: "",
                composerDraft: "",
                replyQuote: null, // { key, author, text }
                activeInlineReplyKey: null, // post key with open inline reply box
                inlineReplyDraft: "",
                launchedFromDesktop: false,
                newChatModalOpen: false,

                // Kontextové menu
                contextMenu: { open: false, x: 0, y: 0, targetType: null, targetId: null, submenu: null },

                // Notifikační nastavení modal
                notifModal: { open: false, targetType: null, targetId: null, targetName: "", mode: "all" },

                // Kalendář
                activeCalendars: { personal: true, company: true },
                events: [
                    { id: "ev_standup", dayIdx: 1, hour: "10:00", title: "Pravidelný Standup", cal: "personal", duration: 1, desc: "Týdenní synchronizace úkolů." },
                    { id: "ev_skoleni", dayIdx: 4, hour: "11:00", title: "Školení M365", cal: "company", duration: 1, desc: "Ukázka novinek v Teams 2.1." },
                    { id: "ev_porada", dayIdx: 3, hour: "14:00", title: "Porada k rozpočtu Q2", cal: "personal", duration: 1, desc: "Kontrola souboru Rozpocet_2026.xlsx." }
                ],
                newEventModalOpen: false,
                eventTab: "details", // 'details' | 'scheduler' | 'poll'
                eventTitle: "Plánování projektu",
                eventDayLabel: "Středa 21. 10. 2026",
                eventTeamsToggle: true,
                selectedFreeSlot: null,
                pollOptions: [
                    { label: "St 21.10.2026 11:05 - 11:30 (25 min)", votes: "3" },
                    { label: "St 21.10.2026 11:35 - 12:00 (25 min)", votes: "3" },
                    { label: "Čt 22.10.2026 12:05 - 12:30 (25 min)", votes: "2 / 1" }
                ],
                eventDetailId: null,

                // Schůzky
                meetNowPopupOpen: false,
                meetingName: "Týmová schůzka",
                meetingPhase: autoActiveMeeting ? "active" : null, // null | 'lobby' | 'active'
                meetingElapsedSec: autoActiveMeeting ? 52 : 0,
                lobbyAudioMode: "computer", // 'computer' | 'phone' | 'room' | 'none'
                includeAudioShare: true,
                presenterMode: "content",
                meetingDropdown: null, // null | 'share' | 'more' | 'react' | 'controls'
                isRecording: false,
                transcriptOn: false,
                captionsOn: false,
                meetingTimerOn: false,
                sharedPpt: null,
                slideIndex: 0,
                micOn: false,
                camOn: true,
                handRaised: false,
                reactionBurst: null,
                meetingLocked: false,
                presentersOrganizer: false,
                peoplePanelOpen: false,
                meetingChatOpen: false,
                meetingChatDraft: "",
                meetingChatMessages: [
                    { author: "Pavla Příkladová", time: "před 2 min", text: "Dobrý den všem, slyšíme se dobře!" }
                ],
                breakoutPanelOpen: false,
                breakoutRoomsOpen: false,
                breakoutRooms: [
                    { id: "room_1", name: "Místnost 1", members: [] },
                    { id: "room_2", name: "Místnost 2", members: [] }
                ],
                participants: ["Vy (Organizátor)", "Pavla Příkladová", "Zbyněk Vzorový", "Tomáš Příkladný"],
                mutedParticipants: [],

                // Vyhledávání & soubory
                searchQuery: "",
                searchDropdownOpen: false,
                attachOpen: false,
                files: [
                    { id: "file_rozpocet_2026", name: "Rozpocet_2026.xlsx", type: "xls", owner: "Jana Testovací", location: "OneDrive > Projekty" },
                    { id: "file_rozpocet_demo", name: "Rozpocet_Demo_2026.xlsx", type: "xls", owner: "Tomáš Příkladný", location: "Dokumenty týmu" },
                    { id: "file_plan", name: "Plan_projektu_Demo.docx", type: "doc", owner: "Pavla Příkladová", location: "Dokumenty týmu" },
                    { id: "file_ppt", name: "Prezentace_Q2.pptx", type: "ppt", owner: "Jana Testovací", location: "OneDrive > Prezentace" }
                ],

                customSections: [],
                collapsedTeams: {},
                collapsedSections: {},
                convTab: "chat", // 'chat' | 'shared' | 'notes' | 'recap' | 'saved'
                threads: {},
                editKey: null,
                reactKey: null,
                pinnedMessages: [],
                savedMessages: [],
                membersTeamId: null,

                teamMembers: {
                    team_projekty: [
                        { name: "Jana Testovací", role: "vlastník" },
                        { name: "Petr Novotný", role: "člen" },
                        { name: "Pavla Příkladová", role: "člen" }
                    ],
                    team_edu: [
                        { name: "Jana Testovací", role: "vlastník" },
                        { name: "Lukáš Vzorový", role: "člen" },
                        { name: "Marek Testovací", role: "člen" }
                    ],
                    team_inovace: [
                        { name: "Filip Ukázkový", role: "vlastník" },
                        { name: "Klára Demová", role: "člen" },
                        { name: "Zbyněk Vzorový", role: "člen" }
                    ]
                },

                activities: [
                    {
                        id: "act1",
                        type: "post",
                        unread: true,
                        author: "Jana Testovací",
                        action: "publikoval(a) novou zprávu",
                        title: "Dotaz na testovací licenci pro nový kurz",
                        preview: "Dobrý den, má někdo volnou testovací licenci, kterou letos nevyužije?",
                        location: "Akademie Vzor > Obecné",
                        time: "16:02",
                        targetType: "channel",
                        targetId: "ch_obecne"
                    },
                    {
                        id: "act2",
                        type: "reaction",
                        unread: true,
                        author: "Petra Ukázková +2",
                        action: "zareagoval(a) na vaši zprávu",
                        title: "Reakce ve skupinovém chatu",
                        preview: "Díky, mrknu na to hned po poradě — zkontroluji i rozpočet na Q2.",
                        location: "Tým Analytiků Demo",
                        time: "13:31",
                        targetType: "chat",
                        targetId: "chat_hrs"
                    },
                    {
                        id: "act3",
                        type: "mention",
                        unread: false,
                        author: "Tomáš Příkladný",
                        action: "vás zmínil(a)",
                        title: "Termín odevzdání projektové dokumentace",
                        preview: "@Jana prosím o připnutí zprávy s termínem v kanálu Projekty.",
                        location: "Projekty > Obecné",
                        time: "11:15",
                        targetType: "channel",
                        targetId: "ch_projekty_obecne"
                    },
                    {
                        id: "act4",
                        type: "tag",
                        unread: false,
                        author: "Pavla Příkladová",
                        action: "zmínil(a) značku @ProjektovyTym",
                        title: "Revize rozpočtu Q2",
                        preview: "Aktualizovala jsem Rozpocet_2026.xlsx ve sdílené složce.",
                        location: "Projekty > Rozpočty a plán",
                        time: "10:04",
                        targetType: "channel",
                        targetId: "ch_projekty_rozpocet"
                    }
                ],

                chats: [
                    {
                        id: "chat_rtdm",
                        name: "Projekt Alfa – Vývoj",
                        initials: "PA",
                        status: "available",
                        unread: false,
                        muted: false,
                        notifMode: "all",
                        section: "favorites",
                        messages: [
                            { author: "Tomáš Příkladný", time: "10:14", text: "Ahoj, tak včera večer se podařilo nasadit opravu databáze a zatím to běží stabilně.", mine: false, reactions: [] },
                            { author: "Já", time: "10:18", text: "Paráda, díky za info! Konečně se tým v klidu vyspí.", mine: true, seen: true, reactions: normalizeReactions("❤️ 2") }
                        ]
                    },
                    {
                        id: "chat_hrs",
                        name: "Tým Analytiků Demo",
                        initials: "TA",
                        status: "busy",
                        unread: true,
                        muted: false,
                        notifMode: "all",
                        section: "favorites",
                        messages: [
                            { author: "Petra Ukázková", time: "12:50", text: "Kolegové, posílám aktualizovanou tabulku výsledků a prosím o kontrolu na rozpočet na Q2.", mine: false, reactions: [] },
                            { author: "Já", time: "13:03", text: "Díky, mrknu na to hned po poradě a zkontroluji i rozpočet na Q2.", mine: true, seen: true, reactions: normalizeReactions("👍 1") },
                            { author: "Lukáš Vzorový", time: "13:05", text: "Můžeme k tomu dnes udělat krátkou okamžitou schůzku?", mine: false, reactions: [] }
                        ]
                    },
                    {
                        id: "chat_klima",
                        name: "Klára Demová",
                        initials: "KD",
                        status: "away",
                        unread: false,
                        muted: false,
                        notifMode: "all",
                        section: "chats",
                        messages: [
                            { author: "Klára Demová", time: "Včera", text: "Ahoj, pošleš mi prosím odkaz na ten záznam ze školení?", mine: false, reactions: [] }
                        ]
                    },
                    {
                        id: "chat_marek",
                        name: "Marek Testovací",
                        initials: "MT",
                        status: "offline",
                        unread: false,
                        muted: false,
                        notifMode: "all",
                        section: "chats",
                        messages: [
                            { author: "Marek Testovací", time: "Včera", text: "Zítra mám Home Office, budu na Teams.", mine: false, reactions: [] }
                        ]
                    }
                ],

                teamsList: [
                    {
                        id: "team_projekty",
                        name: "Projekty",
                        short: "P",
                        colorCls: "teal",
                        notifMode: "all",
                        channels: [
                            {
                                id: "ch_projekty_obecne",
                                name: "Obecné",
                                unread: false,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Petr Novotný",
                                        time: "09:15",
                                        title: "Termín odevzdání projektové dokumentace",
                                        body: "Termín odevzdání projektové dokumentace: pátek 23. 10. 2026 v 15:00. Prosím zkontrolujte kompletnost příloh včetně finálního rozpočtu.",
                                        reactions: [{ emoji: "👍", count: 3 }]
                                    }
                                ]
                            },
                            {
                                id: "ch_projekty_rozpocet",
                                name: "Rozpočty a plán",
                                unread: false,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Pavla Příkladová",
                                        time: "10:04",
                                        title: "Rozpočet na Q2 – finální revize",
                                        body: "Nahrála jsem aktualizovaný soubor Rozpocet_2026.xlsx. Prosím o připomínky do konce týdne.",
                                        reactions: [{ emoji: "❤️", count: 1 }]
                                    }
                                ]
                            }
                        ]
                    },
                    {
                        id: "team_edu",
                        name: "Akademie Vzor",
                        short: "AV",
                        colorCls: "",
                        notifMode: "all",
                        channels: [
                            {
                                id: "ch_obecne",
                                name: "Obecné",
                                unread: false,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Jana Testovací",
                                        time: "16:02",
                                        title: "Dotaz na testovací licenci pro nový kurz",
                                        body: "Dobrý den, má někdo k dispozici testovací licenci, kterou letos nevyužijete?",
                                        reactions: []
                                    }
                                ]
                            },
                            {
                                id: "ch_copilot",
                                name: "01 - Copilot",
                                unread: false,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Lektor Demo",
                                        time: "14:10",
                                        title: "Tipy na nejlepší prompty",
                                        body: "Vyzkoušejte shrnutí dlouhých dokumentů jedním příkazem.",
                                        reactions: []
                                    }
                                ]
                            },
                            {
                                id: "ch_outlook",
                                name: "02 - Outlook",
                                unread: false,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Lektor Vzor",
                                        time: "11:00",
                                        title: "Pravidla a podpisy",
                                        body: "Jak si nastavit automatický podpis a třídění pošty.",
                                        reactions: []
                                    }
                                ]
                            },
                            {
                                id: "ch_teams",
                                name: "03 - Teams",
                                unread: true,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Lektor Vzor",
                                        time: "09:30",
                                        title: "Chat a komunikace v Teams – Co si ukážeme",
                                        body: "• Individuální a skupinový chat\n• Reakce na zprávy 👍 ❤️ 😊\n• Odpovídání ve vlákně\n• Označení kolegy pomocí @mention\n• Editace a mazání vlastních zpráv",
                                        videoTitle: "Teams - digitalni minimum - Zaznam schuzky.mp4",
                                        videoMeta: "personal > jana_demo",
                                        reactions: [{ emoji: "👍", count: 2 }]
                                    }
                                ]
                            },
                            {
                                id: "ch_kampane",
                                name: "99 - Hlučné notifikace (Kampaně)",
                                unread: true,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Systémový Bot",
                                        time: "16:10",
                                        title: "Systémové hlášení #402",
                                        body: "Tento kanál generuje desítky upozornění. Klikněte na něj pravým tlačítkem myši (nebo •••) a zvolte Ztlumit.",
                                        reactions: []
                                    }
                                ]
                            }
                        ]
                    },
                    {
                        id: "team_inovace",
                        name: "Inovační komunita Demo",
                        short: "IK",
                        colorCls: "amber",
                        notifMode: "all",
                        channels: [
                            {
                                id: "ch_ino_1",
                                name: "01 Nápady a testování",
                                unread: false,
                                muted: false,
                                notifMode: "all",
                                posts: [
                                    {
                                        author: "Filip Ukázkový",
                                        time: "Včera",
                                        title: "Testování Power Automate",
                                        body: "Sdílejte zde své nápady na automatizaci rutinních úkolů.",
                                        reactions: []
                                    }
                                ]
                            }
                        ]
                    }
                ]
            };

            // Normalize reactions on every loaded message/post defensively
            this.state.chats.forEach((ch) => ch.messages.forEach((m) => { m.reactions = normalizeReactions(m.reactions); }));
            this.state.teamsList.forEach((t) => t.channels.forEach((ch) => ch.posts.forEach((p) => { p.reactions = normalizeReactions(p.reactions); })));

            this._keydownHandler = (e) => {
                if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === "e" || e.key.toLowerCase() === "g")) {
                    e.preventDefault();
                    const inp = this.container?.querySelector("#tm-top-search");
                    if (inp) {
                        inp.focus();
                        inp.select();
                    }
                } else if (e.key === "Escape") {
                    const s = this.state;
                    if (!s) return;
                    let changed = false;
                    if (s.contextMenu.open) { s.contextMenu.open = false; s.contextMenu.submenu = null; changed = true; }
                    if (s.searchDropdownOpen) { s.searchDropdownOpen = false; changed = true; }
                    if (s.appsFlyoutOpen) { s.appsFlyoutOpen = false; changed = true; }
                    if (s.presenceOpen || s.settingsOpen) { s.presenceOpen = false; s.settingsOpen = false; changed = true; }
                    if (s.attachOpen) { s.attachOpen = false; changed = true; }
                    if (s.meetingDropdown) { s.meetingDropdown = null; changed = true; }
                    if (changed) this.render();
                }
            };
            document.addEventListener("keydown", this._keydownHandler);

            if (this.state.meetingPhase === "active") {
                this.startMeetingTimer();
            }

            this.render();
        },

        destroy() {
            this.stopMeetingTimer();
            if (this._burstTimer) {
                clearTimeout(this._burstTimer);
                this._burstTimer = null;
            }
            if (this._keydownHandler) {
                document.removeEventListener("keydown", this._keydownHandler);
                this._keydownHandler = null;
            }
            if (this._createdEmbedCss) {
                document.getElementById("dynamic-css-teams-embed")?.remove();
                this._createdEmbedCss = false;
            }
            document.getElementById("dynamic-css-onedrive-teams")?.remove();
        },

        startMeetingTimer() {
            this.stopMeetingTimer();
            this._meetingTimer = setInterval(() => {
                if (!this.state || this.state.meetingPhase !== "active") {
                    this.stopMeetingTimer();
                    return;
                }
                this.state.meetingElapsedSec = (this.state.meetingElapsedSec || 0) + 1;
                const el = this.container?.querySelector("#tm-meeting-clock");
                if (el) el.textContent = formatMmSs(this.state.meetingElapsedSec);
            }, 1000);
        },

        stopMeetingTimer() {
            if (this._meetingTimer) {
                clearInterval(this._meetingTimer);
                this._meetingTimer = null;
            }
        },

        getUnreadCounts() {
            const s = this.state;
            const actUnread = s.activities.filter((a) => a.unread).length;
            let chatUnread = s.chats.filter((c) => c.unread).length;
            s.teamsList.forEach((t) => t.channels.forEach((ch) => { if (ch.unread) chatUnread++; }));
            return { actUnread, chatUnread };
        },

        findChannel(chId) {
            for (const tm of this.state.teamsList) {
                const found = tm.channels.find((c) => c.id === chId);
                if (found) return { team: tm, channel: found };
            }
            return null;
        },

        findMessage(key) {
            if (!key) return null;
            const parts = String(key).split("|");
            const containerId = parts[0];
            const idx = Number(parts[1]);
            const chat = this.state.chats.find((c) => c.id === containerId);
            if (chat && chat.messages[idx]) return { obj: chat.messages[idx], parent: chat, type: "chat", idx };
            const chInfo = this.findChannel(containerId);
            if (chInfo && chInfo.channel.posts[idx]) return { obj: chInfo.channel.posts[idx], parent: chInfo.channel, team: chInfo.team, type: "channel", idx };
            return null;
        },

        saveMessage(key) {
            const found = this.findMessage(key);
            if (!found) return;
            const m = found.obj;
            m.saved = true;
            const text = found.type === "channel" ? (m.title ? m.title + " – " + m.body : m.body) : m.text;
            const existing = this.state.savedMessages.find((x) => x.key === key);
            if (!existing) {
                this.state.savedMessages.push({
                    key,
                    author: m.author,
                    time: m.time,
                    text,
                    chatName: found.parent.name
                });
            }
            this.render();
            this.callbacks.onInfo("Zpráva byla přidána do Uloženo.");
            this.callbacks.onAction({ action: "save_message", targetId: key });
        },

        pinMessage(key) {
            const found = this.findMessage(key);
            if (!found) return;
            found.obj.pinned = !found.obj.pinned;
            if (found.obj.pinned) {
                if (!this.state.pinnedMessages.includes(key)) this.state.pinnedMessages.push(key);
                this.callbacks.onInfo("Zpráva byla připnuta pro všechny členy.");
            } else {
                this.state.pinnedMessages = this.state.pinnedMessages.filter((k) => k !== key);
                this.callbacks.onInfo("Připnutí zprávy bylo zrušeno.");
            }
            this.render();
            if (found.obj.pinned) {
                this.callbacks.onAction({ action: "pin_message", targetId: key });
            }
        },

        pushNav(rail, type, id) {
            const s = this.state;
            s.navHistory = s.navHistory.slice(0, s.navIndex + 1);
            s.navHistory.push({ rail, type, id });
            s.navIndex = s.navHistory.length - 1;
        },

        preserveFocusRender(selector) {
            const prev = selector ? this.container?.querySelector(selector) : null;
            const start = prev && typeof prev.selectionStart === "number" ? prev.selectionStart : null;
            const end = prev && typeof prev.selectionEnd === "number" ? prev.selectionEnd : null;
            this.render();
            if (selector) {
                const next = this.container?.querySelector(selector);
                if (next) {
                    next.focus();
                    if (start !== null && end !== null && typeof next.setSelectionRange === "function") {
                        try { next.setSelectionRange(start, end); } catch (err) {}
                    }
                }
            }
        },

        render() {
            const s = this.state;
            const counts = this.getUnreadCounts();
            const canBack = s.navIndex > 0;
            const canFwd = s.navIndex < s.navHistory.length - 1;

            this.container.innerHTML = `
                <div class="tm-app" id="tm-root">
                    <!-- HORNÍ LIŠTA TEAMS 2.1 -->
                    <header class="tm-titlebar">
                        <div class="tm-titlebar-left">
                            <button class="tm-tb-btn" id="tm-toggle-pane" title="${s.paneCollapsed ? "Zobrazit boční panel" : "Sbalit boční panel"}">${ICONS.panel()}</button>
                            <button class="tm-tb-btn" id="tm-nav-back" title="Zpět" ${canBack ? "" : "disabled"}>${ICONS.chevLeft()}</button>
                            <button class="tm-tb-btn" id="tm-nav-fwd" title="Vpřed" ${canFwd ? "" : "disabled"}>${ICONS.chevRight()}</button>
                        </div>

                        <div class="tm-search-wrap" id="tm-search-wrap">
                            <div class="tm-search-box">
                                <span style="color:#99a0ad; display:inline-flex;">${ICONS.search()}</span>
                                <input type="text" id="tm-top-search" value="${escapeHtml(s.searchQuery)}" placeholder="Hledat (Ctrl+E) nebo stisknutím Ctrl+G přejít na kanál" autocomplete="off">
                                ${s.searchQuery ? `<button class="tm-search-clear" id="tm-search-clear" title="Vymazat">${ICONS.close()}</button>` : ""}
                            </div>
                            ${s.searchDropdownOpen && s.activeRail !== "onedrive" ? this.renderGlobalSearchDropdown() : ""}
                        </div>

                        <div class="tm-titlebar-right">
                            ${s.launchedFromDesktop ? `
                                <button class="tm-back-win11" id="tm-back-to-win11">Plocha Windows 11</button>
                            ` : ""}
                            <button class="tm-tb-btn" id="tm-tb-settings" title="Nastavení a další možnosti">${ICONS.dots()}</button>
                            <div class="tm-user-avatar" id="tm-user-avatar-btn" title="Profil a stav">
                                JT<span class="tm-status-dot ${escapeHtml(s.presence)}"></span>
                            </div>
                            ${s.settingsOpen ? this.renderSettingsPopover() : ""}
                            ${s.presenceOpen ? this.renderPresencePopover() : ""}
                        </div>
                    </header>

                    <!-- HLAVNÍ TĚLO -->
                    <div class="tm-body">
                        <!-- 9POLOŽKOVÝ LEVÝ RAIL -->
                        <nav class="tm-rail" aria-label="Hlavní navigace Teams">
                            <button class="tm-rail-item ${s.activeRail === "activity" ? "active" : ""}" data-rail="activity" title="Aktivita">
                                ${ICONS.bell()}
                                <span class="tm-rail-label">Aktivita</span>
                                ${counts.actUnread > 0 ? `<span class="tm-rail-badge">${counts.actUnread}</span>` : ""}
                            </button>
                            <button class="tm-rail-item ${s.activeRail === "chat" ? "active" : ""}" data-rail="chat" title="Chat">
                                ${ICONS.chat()}
                                <span class="tm-rail-label">Chat</span>
                                ${counts.chatUnread > 0 ? `<span class="tm-rail-badge">${counts.chatUnread}</span>` : ""}
                            </button>
                            <button class="tm-rail-item ${s.activeRail === "calendar" ? "active" : ""}" data-rail="calendar" title="Kalendář">
                                ${ICONS.calendar()}
                                <span class="tm-rail-label">Kalendář</span>
                            </button>
                            <button class="tm-rail-item ${s.activeRail === "calls" ? "active" : ""}" data-rail="calls" title="Hovory">
                                ${ICONS.phone()}
                                <span class="tm-rail-label">Hovory</span>
                            </button>
                            <button class="tm-rail-item ${s.activeRail === "onedrive" ? "active" : ""}" data-rail="onedrive" title="OneDrive">
                                ${ICONS.cloud()}
                                <span class="tm-rail-label">OneDrive</span>
                            </button>
                            <button class="tm-rail-item ${s.activeRail === "loop" ? "active" : ""}" data-rail="loop" title="Loop">
                                ${ICONS.loop()}
                                <span class="tm-rail-label">Loop</span>
                            </button>
                            <button class="tm-rail-item ${s.activeRail === "planner" ? "active" : ""}" data-rail="planner" title="Planner">
                                ${ICONS.planner()}
                                <span class="tm-rail-label">Planner</span>
                            </button>

                            ${s.pinnedApps.map((appId) => {
                                const app = APP_CATALOG.find((a) => a.id === appId);
                                if (!app) return "";
                                return `
                                    <button class="tm-rail-item" data-launch-app="${escapeHtml(app.id)}" title="${escapeHtml(app.name)}">
                                        <span class="tm-app-icon" style="width:20px;height:20px;font-size:10px;background:${app.color}">${escapeHtml(app.badge)}</span>
                                        <span class="tm-rail-label">${escapeHtml(app.name)}</span>
                                    </button>
                                `;
                            }).join("")}

                            <div class="tm-rail-spacer"></div>
                            <button class="tm-rail-item ${s.appsFlyoutOpen && s.appsFlyoutMode === "apps" ? "active" : ""}" id="tm-btn-apps-plus" title="Aplikace">
                                ${ICONS.appsPlus()}
                                <span class="tm-rail-label">Aplikace</span>
                            </button>
                            <button class="tm-rail-item ${s.appsFlyoutOpen && s.appsFlyoutMode === "more" ? "active" : ""}" id="tm-btn-apps-flyout" title="Více aplikací">
                                ${ICONS.dots()}
                                <span class="tm-rail-label">Více</span>
                            </button>
                        </nav>

                        ${s.appsFlyoutOpen ? this.renderAppsFlyout() : ""}

                        ${s.activeRail === "activity" ? this.renderActivityView() : ""}
                        ${s.activeRail === "chat" ? this.renderChatAndChannelsView() : ""}
                        ${s.activeRail === "calendar" ? this.renderCalendarView() : ""}
                        ${s.activeRail === "calls" ? this.renderCallsView() : ""}
                        ${s.activeRail === "loop" ? this.renderLoopView() : ""}
                        ${s.activeRail === "planner" ? this.renderPlannerView() : ""}
                        ${s.activeRail === "onedrive" ? this.renderOneDriveInsideTeams() : ""}
                    </div>

                    ${s.contextMenu.open ? this.renderContextMenu() : ""}
                    ${s.notifModal.open ? this.renderNotifModal() : ""}
                    ${s.newChatModalOpen ? this.renderNewChatModal() : ""}
                    ${s.newEventModalOpen ? this.renderNewEventModal() : ""}
                    ${s.eventDetailId ? this.renderEventDetailModal() : ""}
                    ${s.meetNowPopupOpen ? this.renderMeetNowPopup() : ""}
                    ${s.membersTeamId ? this.renderMembersModal() : ""}
                    ${s.meetingPhase ? this.renderMeetingStage() : ""}
                </div>
            `;

            this.bindEvents();

            if (s.activeRail === "onedrive" && window.SandboxModules.onedrive?.bindEmbeddedEvents) {
                window.SandboxModules.onedrive.bindEmbeddedEvents(this.container);
            }
        },

        renderSettingsPopover() {
            return `
                <div class="tm-tb-popover" data-stop-prop="1">
                    <div class="tm-ctx-item" data-settings-action="theme">${ICONS.settings()}<span class="tm-ctx-item-label">Vzhled: Tmavý</span></div>
                    <div class="tm-ctx-item" data-settings-action="notif">${ICONS.bellSm()}<span class="tm-ctx-item-label">Oznámení</span></div>
                    <div class="tm-ctx-item" data-settings-action="shortcuts">${ICONS.compose()}<span class="tm-ctx-item-label">Klávesové zkratky</span><span class="tm-ctx-shortcut">Ctrl+E</span></div>
                    <div class="tm-ctx-divider"></div>
                    <div class="tm-ctx-item" data-settings-action="about"><span class="tm-ctx-item-label" style="color:#9ba0ad;">Microsoft Teams 2.1 (Simulátor)</span></div>
                </div>
            `;
        },

        renderPresencePopover() {
            const s = this.state;
            return `
                <div class="tm-tb-popover" data-stop-prop="1">
                    <div class="tm-profile-head">
                        <div class="tm-user-avatar">JT<span class="tm-status-dot ${escapeHtml(s.presence)}"></span></div>
                        <div>
                            <div class="tm-profile-name">Jana Testovací</div>
                            <div class="tm-profile-mail">jana.testovaci@demo-firma.cz</div>
                        </div>
                    </div>
                    <div style="padding:4px 0;">
                        ${PRESENCE_OPTIONS.map((p) => `
                            <div class="tm-ctx-item" data-set-presence="${p.id}">
                                <span class="tm-status-dot-sm ${p.id}"></span>
                                <span class="tm-ctx-item-label">${escapeHtml(p.label)}</span>
                                ${s.presence === p.id ? ICONS.check() : ""}
                            </div>
                        `).join("")}
                    </div>
                </div>
            `;
        },

        renderGlobalSearchDropdown() {
            const q = (this.state.searchQuery || "").trim().toLowerCase();
            if (!q) {
                return `
                    <div class="tm-global-search-dropdown" data-stop-prop="1">
                        <div class="tm-search-empty">Zadejte výraz a stiskněte Enter (např. <strong>rozpočet</strong> nebo <strong>termín</strong>).</div>
                    </div>
                `;
            }

            const msgHits = [];
            this.state.chats.forEach((c) => {
                c.messages.forEach((m, mi) => {
                    if (m.text.toLowerCase().includes(q) || m.author.toLowerCase().includes(q)) {
                        msgHits.push({ type: "chat", id: c.id, title: c.name, sub: m.author + ": " + m.text, mi });
                    }
                });
            });
            this.state.teamsList.forEach((t) => {
                t.channels.forEach((ch) => {
                    ch.posts.forEach((p, pi) => {
                        if ((p.title + " " + p.body + " " + p.author).toLowerCase().includes(q)) {
                            msgHits.push({ type: "channel", id: ch.id, title: t.name + " › " + ch.name, sub: (p.title ? p.title + " – " : "") + p.body, pi });
                        }
                    });
                });
            });

            const fileHits = this.state.files.filter((f) => (f.name + " " + f.location).toLowerCase().includes(q));
            const chanHits = [];
            this.state.chats.forEach((c) => { if (c.name.toLowerCase().includes(q)) chanHits.push({ type: "chat", id: c.id, title: c.name, sub: "Chat" }); });
            this.state.teamsList.forEach((t) => t.channels.forEach((ch) => {
                if ((ch.name + " " + t.name).toLowerCase().includes(q)) chanHits.push({ type: "channel", id: ch.id, title: ch.name, sub: t.name });
            }));

            if (!msgHits.length && !fileHits.length && !chanHits.length) {
                return `
                    <div class="tm-global-search-dropdown" data-stop-prop="1">
                        <div class="tm-search-empty">Pro výraz „${escapeHtml(this.state.searchQuery)}“ nebylo nic nalezeno.</div>
                    </div>
                `;
            }

            return `
                <div class="tm-global-search-dropdown" data-stop-prop="1">
                    ${msgHits.length ? `<div class="tm-search-group-label">Zprávy a příspěvky (${msgHits.length})</div>` : ""}
                    ${msgHits.map((h) => `
                        <div class="tm-search-hit-row" data-jump-type="${h.type}" data-jump-id="${escapeHtml(h.id)}">
                            <span style="color:#9ba1ff; padding-top:2px;">${ICONS.chatSm()}</span>
                            <div class="tm-search-hit-body">
                                <div class="tm-search-hit-title">${highlightMatch(h.title, this.state.searchQuery)}</div>
                                <div class="tm-search-hit-sub">${highlightMatch(h.sub, this.state.searchQuery)}</div>
                            </div>
                        </div>
                    `).join("")}
                    ${fileHits.length ? `<div class="tm-search-group-label">Soubory (${fileHits.length})</div>` : ""}
                    ${fileHits.map((f) => `
                        <div class="tm-search-hit-row" data-jump-file="${escapeHtml(f.id)}">
                            <span style="color:#45b874; padding-top:2px;">${ICONS.file()}</span>
                            <div class="tm-search-hit-body">
                                <div class="tm-search-hit-title">${highlightMatch(f.name, this.state.searchQuery)}</div>
                                <div class="tm-search-hit-sub">${escapeHtml(f.location)} · ${escapeHtml(f.owner)}</div>
                            </div>
                        </div>
                    `).join("")}
                    ${chanHits.length ? `<div class="tm-search-group-label">Chaty a kanály (${chanHits.length})</div>` : ""}
                    ${chanHits.map((h) => `
                        <div class="tm-search-hit-row" data-jump-type="${h.type}" data-jump-id="${escapeHtml(h.id)}">
                            <span style="color:#9ba0ad; padding-top:2px;">${ICONS.people()}</span>
                            <div class="tm-search-hit-body">
                                <div class="tm-search-hit-title">${highlightMatch(h.title, this.state.searchQuery)}</div>
                                <div class="tm-search-hit-sub">${escapeHtml(h.sub)}</div>
                            </div>
                        </div>
                    `).join("")}
                </div>
            `;
        },

        renderOneDriveInsideTeams() {
            const od = window.SandboxModules.onedrive;
            if (od) {
                ensureStylesheet("dynamic-css-onedrive-teams", "onedrive_teams.css?v=" + ASSET_VERSION);
                if (typeof od.initEmbedded === "function") {
                    od.initEmbedded("teams", this.callbacks, this.container);
                } else {
                    if (!od.state && typeof od.initStateOnly === "function") {
                        od.initStateOnly(this.container, this.callbacks);
                    }
                    if (od.state) od.state.environment = "teams";
                    od.callbacks = this.callbacks;
                    od.container = this.container;
                }
                return od.renderEmbeddedOneDrive("teams");
            }
            return `<div class="tm-simple-view"><p class="tm-muted">Modul OneDrive se nepodařilo načíst.</p></div>`;
        },

        renderAppsFlyout() {
            const s = this.state;
            const q = s.appSearchQuery.toLowerCase();
            const filtered = APP_CATALOG.filter((a) => !q || a.name.toLowerCase().includes(q));
            return `
                <div class="tm-apps-flyout" data-stop-prop="1">
                    <div class="tm-apps-search-wrap">
                        <span style="color:#9ba0ad;display:inline-flex;">${ICONS.search()}</span>
                        <input type="text" class="tm-apps-search" id="tm-apps-search-inp" value="${escapeHtml(s.appSearchQuery)}" placeholder="Hledat aplikace">
                    </div>
                    <div class="tm-apps-list">
                        ${filtered.map((a) => {
                            const isPinned = s.pinnedApps.includes(a.id);
                            return `
                                <div class="tm-app-row ${a.id === "onedrive" ? "highlight" : ""}" data-launch-app="${escapeHtml(a.id)}">
                                    <span class="tm-app-icon" style="background:${a.color}">${escapeHtml(a.badge)}</span>
                                    <span>${escapeHtml(a.name)}</span>
                                    <button class="tm-pin-btn ${isPinned ? "pinned" : ""}" data-pin-app="${escapeHtml(a.id)}" title="${isPinned ? "Odepnout z lišty" : "Připnout do lišty"}">
                                        ${ICONS.pin()}
                                    </button>
                                </div>
                            `;
                        }).join("") || `<div class="tm-muted" style="padding:10px;text-align:center;">Žádná aplikace nenalezena.</div>`}
                    </div>
                </div>
            `;
        },

        renderActivityView() {
            const s = this.state;
            const filtered = s.activities.filter((a) => {
                if (s.activityFilter === "unread") return a.unread;
                if (s.activityFilter === "mentions") return a.type === "mention";
                if (s.activityFilter === "tags") return a.type === "tag";
                if (s.activityFilter === "reactions") return a.type === "reaction";
                return true;
            });
            const current = s.activities.find((a) => a.id === s.selectedActivityId) || filtered[0] || s.activities[0];

            return `
                <aside class="tm-list-pane ${s.paneCollapsed ? "collapsed" : ""}">
                    <div class="tm-pane-header">
                        <h2>Aktivita</h2>
                        <div class="tm-pane-actions">
                            <button class="tm-icon-btn" title="Nastavení oznámení" data-dots-type="notif" data-dots-id="activity">${ICONS.dots()}</button>
                            <button class="tm-icon-btn" title="Hledat" id="tm-focus-search">${ICONS.search()}</button>
                        </div>
                    </div>
                    <div class="tm-filter-pills">
                        <span class="tm-pill ${s.activityFilter === "unread" ? "active" : ""}" data-act-filter="unread">Nepřečtené</span>
                        <span class="tm-pill ${s.activityFilter === "mentions" ? "active" : ""}" data-act-filter="mentions">@Zmínky</span>
                        <span class="tm-pill ${s.activityFilter === "tags" ? "active" : ""}" data-act-filter="tags">Zmínky značek</span>
                        <span class="tm-pill ${s.activityFilter === "reactions" ? "active" : ""}" data-act-filter="reactions">Reakce</span>
                    </div>
                    <div class="tm-tree-scroll">
                        ${filtered.map((act) => `
                            <div class="tm-activity-card ${current && act.id === current.id ? "active" : ""} ${act.unread ? "unread" : ""}"
                                 data-act-click="${escapeHtml(act.id)}"
                                 data-ctx-type="activity"
                                 data-ctx-id="${escapeHtml(act.id)}">
                                <div class="tm-act-avatar-wrap">
                                    <span class="tm-mini-avatar lg">${escapeHtml(getInitials(act.author))}</span>
                                    <span class="tm-act-mini-badge">${act.type === "reaction" ? "❤️" : act.type === "mention" ? "@" : "💬"}</span>
                                </div>
                                <div class="tm-act-content">
                                    <div class="tm-act-top">
                                        <div class="tm-act-title"><strong>${escapeHtml(act.author)}</strong> ${escapeHtml(act.action)}</div>
                                        <span class="tm-act-time">${escapeHtml(act.time)}</span>
                                    </div>
                                    <div class="tm-act-preview">${escapeHtml(act.preview)}</div>
                                    <div class="tm-act-meta">${escapeHtml(act.location)}</div>
                                </div>
                            </div>
                        `).join("") || `<div class="tm-empty-tab">Žádná aktivita v tomto filtru.</div>`}
                    </div>
                </aside>
                <section class="tm-main-pane">
                    ${current ? `
                        <div class="tm-conv-header">
                            <div class="tm-conv-tabs">
                                <span class="tm-team-square teal">${escapeHtml(getInitials(current.location))}</span>
                                <div>
                                    <div class="tm-conv-title">${escapeHtml(current.location)}</div>
                                    <div class="tm-conv-sub">${escapeHtml(current.title)}</div>
                                </div>
                            </div>
                            <div class="tm-conv-actions">
                                <button class="tm-btn-dark" id="tm-act-go-target" data-jump-type="${escapeHtml(current.targetType)}" data-jump-id="${escapeHtml(current.targetId)}">
                                    ${ICONS.openWin()} Přejít na kanál
                                </button>
                            </div>
                        </div>
                        <div class="tm-messages-area">
                            <div class="tm-channel-post">
                                <div class="tm-post-inner">
                                    <div class="tm-post-head">
                                        <span class="tm-mini-avatar lg">${escapeHtml(getInitials(current.author))}</span>
                                        <span class="tm-post-author">${escapeHtml(current.author)}</span>
                                        <span class="tm-muted">${escapeHtml(current.time)}</span>
                                    </div>
                                    <div class="tm-post-title">${escapeHtml(current.title)}</div>
                                    <div class="tm-post-body">${formatMessageText(current.preview)}</div>
                                </div>
                            </div>
                        </div>
                        <div class="tm-composer-wrap">
                            <div class="tm-composer-box">
                                <div class="tm-composer-row">
                                    <input type="text" class="tm-composer-input" id="tm-act-reply-inp" placeholder="Odpovědět ve vlákně...">
                                    <div class="tm-composer-tools">
                                        <button class="tm-tool-btn tm-send-btn" id="tm-act-reply-send" title="Odeslat">${ICONS.send()}</button>
                                    </div>
                                </div>
                            </div>
                        </div>
                    ` : `<div class="tm-empty-tab">Vyberte položku vlevo.</div>`}
                </section>
            `;
        },

        renderChatAndChannelsView() {
            const s = this.state;
            const showChats = s.chatFilter === "all" || s.chatFilter === "chats" || s.chatFilter === "unread";
            const showChannels = s.chatFilter === "all" || s.chatFilter === "channels" || s.chatFilter === "unread";

            const isChannel = s.selectedItemType === "channel";
            let activeObj = null;
            let activeTeam = null;
            if (isChannel) {
                const info = this.findChannel(s.selectedItemId) || this.findChannel("ch_teams");
                if (info) { activeObj = info.channel; activeTeam = info.team; }
            } else {
                activeObj = s.chats.find((c) => c.id === s.selectedItemId) || s.chats[0];
            }

            const pinnedItems = [];
            if (activeObj && s.convTab === "chat") {
                const arr = isChannel ? activeObj.posts : activeObj.messages;
                arr.forEach((m, idx) => {
                    if (m.pinned) {
                        pinnedItems.push({
                            key: activeObj.id + "|" + idx,
                            label: isChannel ? (m.title || m.body) : m.text
                        });
                    }
                });
            }

            const memberCount = isChannel
                ? (this.state.teamMembers[activeTeam?.id]?.length || 3)
                : 8;

            return `
                <aside class="tm-list-pane ${s.paneCollapsed ? "collapsed" : ""}">
                    <div class="tm-pane-header">
                        <h2>Chat</h2>
                        <div class="tm-pane-actions">
                            <button class="tm-icon-btn" title="Další možnosti" data-dots-type="notif" data-dots-id="global_chat">${ICONS.dots()}</button>
                            <button class="tm-icon-btn" title="Hledat" id="tm-focus-search">${ICONS.search()}</button>
                            <button class="tm-icon-btn" title="Nový chat" id="tm-new-chat-btn">${ICONS.compose()}</button>
                        </div>
                    </div>

                    <div class="tm-filter-pills">
                        <span class="tm-pill ${s.chatFilter === "unread" ? "active" : ""}" data-filter="unread">Nepřečtené</span>
                        <span class="tm-pill ${s.chatFilter === "channels" ? "active" : ""}" data-filter="channels">Kanály</span>
                        <span class="tm-pill ${s.chatFilter === "chats" ? "active" : ""}" data-filter="chats">Chaty</span>
                        <span class="tm-pill" data-filter="all" title="Zobrazit vše">${s.chatFilter !== "all" ? ICONS.close() : ICONS.chevDown()}</span>
                    </div>

                    <div class="tm-tree-scroll">
                        <div class="tm-tree-item" id="tm-quick-copilot">
                            <div class="tm-item-left">${ICONS.copilot()}<span class="tm-item-text">Copilot</span></div>
                        </div>

                        <div class="tm-section-label" data-toggle-section="quick">
                            ${s.collapsedSections.quick ? ICONS.chevRight() : ICONS.chevDown()} Rychlá zobrazení
                        </div>
                        ${s.collapsedSections.quick ? "" : `
                            <div class="tm-tree-item ${s.convTab === "saved" ? "active" : ""}" data-quick="saved">
                                <div class="tm-item-left">
                                    <span style="color:#9ba3b2;display:inline-flex;width:22px;justify-content:center;">${ICONS.bookmark()}</span>
                                    <span class="tm-item-text">Uloženo</span>
                                </div>
                                ${s.savedMessages.length ? `<span class="tm-badge-count">${s.savedMessages.length}</span>` : ""}
                            </div>
                        `}

                        ${showChats ? `
                            ${this.renderChatSection("favorites", "Oblíbené")}
                            ${this.renderChatSection("chats", "Chaty")}
                            ${s.customSections.map((sec) => this.renderChatSection(sec.id, sec.label)).join("")}
                        ` : ""}

                        ${showChannels ? `
                            <div class="tm-section-label" data-toggle-section="teams" style="margin-top:8px;">
                                ${s.collapsedSections.teams ? ICONS.chevRight() : ICONS.chevDown()} Týmy a kanály
                            </div>
                            ${s.collapsedSections.teams ? "" : s.teamsList.map((tm) => `
                                <div class="tm-tree-item tm-team-header" data-toggle-team="${escapeHtml(tm.id)}" data-ctx-type="team" data-ctx-id="${escapeHtml(tm.id)}">
                                    <div class="tm-item-left">
                                        <span style="color:#8c95a6;display:inline-flex;">${s.collapsedTeams[tm.id] ? ICONS.chevRight() : ICONS.chevDown()}</span>
                                        <span class="tm-team-square ${escapeHtml(tm.colorCls || "")}">${escapeHtml(tm.short)}</span>
                                        <span class="tm-item-text">${escapeHtml(tm.name)}</span>
                                        ${tm.notifMode === "off" ? `<span class="tm-muted-ico" title="Oznámení vypnuta">${ICONS.bellOff()}</span>` : ""}
                                    </div>
                                    <div class="tm-item-actions">
                                        <button class="tm-hover-icon-btn" title="Nastavení oznámení" data-open-notif-type="team" data-open-notif-id="${escapeHtml(tm.id)}">${ICONS.bellSm()}</button>
                                        <button class="tm-hover-icon-btn" title="Další možnosti" data-dots-type="team" data-dots-id="${escapeHtml(tm.id)}">${ICONS.dots()}</button>
                                    </div>
                                </div>
                                ${s.collapsedTeams[tm.id] ? "" : tm.channels.filter((ch) => s.chatFilter !== "unread" || ch.unread).map((ch) => `
                                    <div class="tm-tree-item tm-channel-indent ${isChannel && s.selectedItemId === ch.id ? "active" : ""} ${ch.unread ? "unread" : ""}"
                                         data-select-channel="${escapeHtml(ch.id)}"
                                         data-ctx-type="channel"
                                         data-ctx-id="${escapeHtml(ch.id)}">
                                        <div class="tm-item-left">
                                            <span class="tm-item-text">${escapeHtml(ch.name)}</span>
                                            ${ch.muted || ch.notifMode === "off" ? `<span class="tm-muted-ico" title="Ztlumeno">${ICONS.bellOff()}</span>` : ""}
                                        </div>
                                        <div class="tm-item-actions">
                                            <button class="tm-hover-icon-btn" title="Nastavení oznámení" data-open-notif-type="channel" data-open-notif-id="${escapeHtml(ch.id)}">${ICONS.bellSm()}</button>
                                            <button class="tm-hover-icon-btn" title="Další možnosti" data-dots-type="channel" data-dots-id="${escapeHtml(ch.id)}">${ICONS.dots()}</button>
                                        </div>
                                    </div>
                                `).join("")}
                            `).join("")}
                        ` : ""}
                    </div>
                </aside>

                <section class="tm-main-pane">
                    <div class="tm-conv-header">
                        <div class="tm-conv-tabs">
                            <div class="tm-conv-title">
                                ${isChannel
                                    ? `<span class="tm-team-square ${escapeHtml(activeTeam?.colorCls || "")}">${escapeHtml(activeTeam?.short || "T")}</span>`
                                    : `<span class="tm-mini-avatar">${escapeHtml(activeObj?.initials || "CH")}</span>`
                                }
                                <span>${escapeHtml(activeObj?.name || "")}</span>
                                ${activeObj?.muted ? `<span class="tm-muted-ico" title="Ztlumeno">${ICONS.bellOff()}</span>` : ""}
                            </div>
                            <span class="tm-tab-link ${s.convTab === "chat" ? "active" : ""}" data-tab="chat">${isChannel ? "Příspěvky" : "Chat"}</span>
                            <span class="tm-tab-link ${s.convTab === "shared" ? "active" : ""}" data-tab="shared">Sdíleno</span>
                            <span class="tm-tab-link ${s.convTab === "notes" ? "active" : ""}" data-tab="notes">Poznámky</span>
                            <span class="tm-tab-link ${s.convTab === "recap" ? "active" : ""}" data-tab="recap">Rekapitulace</span>
                        </div>
                        <div class="tm-conv-actions">
                            <button class="tm-btn-dark" id="tm-btn-meet-now">${ICONS.video()} Okamžitá schůzka ${ICONS.chevDown()}</button>
                            ${!isChannel ? `<button class="tm-member-count-btn" id="tm-conv-members-btn" title="Členové">${ICONS.people()}<span>${memberCount}</span></button>` : ""}
                            <button class="tm-icon-btn" id="tm-focus-search2" title="Hledat v konverzaci">${ICONS.search()}</button>
                            <button class="tm-icon-btn" id="tm-header-dots" title="Další možnosti" data-dots-type="${isChannel ? "header_channel" : "header_chat"}" data-dots-id="${escapeHtml(activeObj?.id || "")}">${ICONS.dots()}</button>
                        </div>
                    </div>

                    ${pinnedItems.length ? `
                        <div class="tm-pinned-banner">
                            <span style="color:#9ba1ff;display:inline-flex;">${ICONS.pin()}</span>
                            <strong>Připnuto:</strong>
                            <span class="tm-pinned-banner-text">${escapeHtml(pinnedItems[pinnedItems.length - 1].label)}</span>
                            <button class="tm-link-btn" data-pin-msg="${escapeHtml(pinnedItems[pinnedItems.length - 1].key)}">Odepnout</button>
                        </div>
                    ` : ""}

                    <div class="tm-messages-area" id="tm-messages-area">
                        ${s.convTab === "shared" ? this.renderSharedTab() : ""}
                        ${s.convTab === "notes" ? `<div class="tm-empty-tab">Poznámky k této konverzaci zatím nejsou.</div>` : ""}
                        ${s.convTab === "recap" ? `<div class="tm-empty-tab">Rekapitulace schůzek se zobrazí po skončení hovoru se záznamem.</div>` : ""}
                        ${s.convTab === "saved" ? this.renderSavedList() : ""}
                        ${s.convTab === "chat" && activeObj ? `
                            <div class="tm-date-divider">Dnes</div>
                            ${isChannel
                                ? activeObj.posts.map((p, pi) => this.renderPost(activeObj, p, pi)).join("")
                                : activeObj.messages.map((m, mi) => this.renderChatMessage(activeObj.id, m, mi)).join("")
                            }
                        ` : ""}
                    </div>

                    ${s.convTab === "chat" && isChannel && !s.channelComposerOpen ? `
                        <div class="tm-channel-new-post-bar">
                            <button class="tm-btn-purple" id="tm-open-channel-composer">${ICONS.compose()} Publikovat v kanálu</button>
                        </div>
                    ` : ""}

                    ${s.convTab === "chat" && (!isChannel || s.channelComposerOpen) ? this.renderComposer(isChannel) : ""}
                </section>
            `;
        },

        renderComposer(isChannel) {
            const s = this.state;
            return `
                <div class="tm-composer-wrap">
                    ${s.replyQuote && !isChannel ? `
                        <div class="tm-reply-quote-bar">
                            <span>${ICONS.reply()} Odpověď na zprávu od <strong>${escapeHtml(s.replyQuote.author)}</strong>: „${escapeHtml(s.replyQuote.text.slice(0, 70))}“</span>
                            <button class="tm-icon-btn" id="tm-cancel-quote" title="Zrušit odpověď">${ICONS.close()}</button>
                        </div>
                    ` : ""}
                    <div class="tm-composer-box ${s.composerExpanded || isChannel ? "expanded" : ""}">
                        ${isChannel ? `
                            <input type="text" class="tm-composer-subject" id="tm-composer-subject" value="${escapeHtml(s.composerSubject)}" placeholder="Přidat předmět příspěvku">
                        ` : ""}
                        ${s.composerExpanded || isChannel ? `
                            <div class="tm-format-toolbar">
                                <button class="tm-fmt-btn" data-fmt="bold" title="Tučné"><b>B</b></button>
                                <button class="tm-fmt-btn" data-fmt="italic" title="Kurzíva"><i>I</i></button>
                                <button class="tm-fmt-btn" data-fmt="underline" title="Podtržené"><u>U</u></button>
                                <button class="tm-fmt-btn" data-fmt="strike" title="Přeškrtnuté"><s>S</s></button>
                                <span class="tm-fmt-sep"></span>
                                <button class="tm-fmt-btn" data-fmt="ul" title="Odrážkový seznam">•≡</button>
                                <button class="tm-fmt-btn" data-fmt="ol" title="Číslovaný seznam">1≡</button>
                                <button class="tm-fmt-btn" data-fmt="quote" title="Citace">”</button>
                                <button class="tm-fmt-btn" data-fmt="link" title="Vložit odkaz">${ICONS.link()}</button>
                                <button class="tm-fmt-btn" data-fmt="code" title="Kód">&lt;/&gt;</button>
                                <span style="flex:1;"></span>
                                <button class="tm-fmt-btn" id="tm-close-format" title="Zahodit / zavřít formátování">${ICONS.trash()}</button>
                            </div>
                        ` : ""}
                        <div class="tm-composer-row">
                            <textarea class="tm-composer-input" id="tm-msg-input" rows="${s.composerExpanded || isChannel ? 2 : 1}" placeholder="${isChannel ? "Napište příspěvek..." : "Napište zprávu."}">${escapeHtml(s.composerDraft)}</textarea>
                            <div class="tm-composer-tools">
                                <button class="tm-tool-btn ${s.composerExpanded ? "active" : ""}" id="tm-toggle-format" title="Formátování">${ICONS.format()}</button>
                                <button class="tm-tool-btn" id="tm-emoji-insert" title="Vložit emotikon">${ICONS.smile()}</button>
                                <button class="tm-tool-btn ${s.attachOpen ? "active" : ""}" id="tm-attach" title="Přiložit soubor">${ICONS.attach()}</button>
                                <button class="tm-tool-btn" id="tm-loop-insert" title="Komponenta Loop">${ICONS.loop()}</button>
                                <button class="tm-tool-btn tm-send-btn" id="tm-send-msg" title="${isChannel ? "Publikovat" : "Odeslat"}">${ICONS.send()}</button>
                            </div>
                        </div>

                        ${s.attachOpen ? `
                            <div class="tm-attach-popover" data-stop-prop="1">
                                <div class="tm-attach-section-lbl">Nahrát</div>
                                <div class="tm-ctx-item" data-attach-local="1">${ICONS.file()}<span class="tm-ctx-item-label">Nahrát z tohoto počítače</span></div>
                                <div class="tm-ctx-divider"></div>
                                <div class="tm-attach-section-lbl">Procházet cloudové soubory (OneDrive)</div>
                                ${s.files.map((f) => `
                                    <div class="tm-ctx-item" data-attach-file="${escapeHtml(f.id)}">
                                        <span class="tm-file-card-icon ${f.type === "doc" ? "doc" : f.type === "ppt" ? "ppt" : ""}" style="width:20px;height:20px;font-size:9px;">${f.type === "xls" ? "X" : f.type === "ppt" ? "P" : "W"}</span>
                                        <span class="tm-ctx-item-label">${escapeHtml(f.name)}</span>
                                    </div>
                                `).join("")}
                            </div>
                        ` : ""}
                    </div>
                </div>
            `;
        },

        renderChatSection(id, label) {
            const s = this.state;
            let list = s.chats.filter((c) => c.section === id);
            if (s.chatFilter === "unread") list = list.filter((c) => c.unread);
            if (!list.length) return "";
            const collapsed = s.collapsedSections[id];
            return `
                <div class="tm-section-label" data-toggle-section="${escapeHtml(id)}" style="margin-top:8px;">
                    ${collapsed ? ICONS.chevRight() : ICONS.chevDown()} ${escapeHtml(label)}
                </div>
                ${collapsed ? "" : list.map((c) => `
                    <div class="tm-tree-item ${s.selectedItemType === "chat" && s.selectedItemId === c.id && s.convTab !== "saved" ? "active" : ""} ${c.unread ? "unread" : ""}"
                         data-select-chat="${escapeHtml(c.id)}"
                         data-ctx-type="chat"
                         data-ctx-id="${escapeHtml(c.id)}">
                        <div class="tm-item-left">
                            <span class="tm-mini-avatar">${escapeHtml(c.initials)}<span class="tm-status-dot ${escapeHtml(c.status || "available")}"></span></span>
                            <span class="tm-item-text">${escapeHtml(c.name)}</span>
                            ${c.muted || c.notifMode === "off" ? `<span class="tm-muted-ico">${ICONS.bellOff()}</span>` : ""}
                        </div>
                        <div class="tm-item-actions">
                            <button class="tm-hover-icon-btn" title="Další možnosti" data-dots-type="chat" data-dots-id="${escapeHtml(c.id)}">${ICONS.dots()}</button>
                        </div>
                    </div>
                `).join("")}
            `;
        },

        renderPost(channel, p, pi) {
            const key = channel.id + "|" + pi;
            const replies = (this.state.threads && this.state.threads[key]) || [];
            const reactions = normalizeReactions(p.reactions);
            const inlineOpen = this.state.activeInlineReplyKey === key;

            return `
                <article class="tm-channel-post ${p.pinned ? "is-pinned" : ""}" data-ctx-type="post" data-ctx-id="${escapeHtml(key)}">
                    <div class="tm-hover-bar">
                        ${["👍", "❤️", "😂", "😮"].map((e) => `<button class="tm-hb-btn" data-react="${escapeHtml(key)}" data-emoji="${e}" title="Reagovat ${e}">${e}</button>`).join("")}
                        <span class="tm-hb-sep"></span>
                        <button class="tm-hb-btn" data-reply="${escapeHtml(key)}" title="Odpovědět ve vlákně">${ICONS.reply()}</button>
                        <button class="tm-hb-btn" data-pin-msg="${escapeHtml(key)}" title="Připnout">${ICONS.pin()}</button>
                        <button class="tm-hb-btn" data-dots-type="post" data-dots-id="${escapeHtml(key)}" title="Další možnosti">${ICONS.dots()}</button>
                    </div>
                    <div class="tm-post-inner">
                        <div class="tm-post-head">
                            <span class="tm-mini-avatar lg">${escapeHtml(getInitials(p.author))}</span>
                            <span class="tm-post-author">${escapeHtml(p.author)}</span>
                            <span class="tm-muted">${escapeHtml(p.time)}${p.edited ? " · Upraveno" : ""}</span>
                            ${p.pinned ? `<span class="tm-post-badge-pin">${ICONS.pin()} Připnuto</span>` : ""}
                            ${p.saved ? `<span class="tm-post-badge-pin">${ICONS.bookmark()} Uloženo</span>` : ""}
                        </div>
                        ${p.title ? `<div class="tm-post-title">${escapeHtml(p.title)}</div>` : ""}
                        <div class="tm-post-body">${formatMessageText(p.body)}</div>
                        ${p.videoTitle ? `
                            <div class="tm-video-card" id="tm-play-video">
                                <div class="tm-video-top">
                                    <div class="tm-video-ico">${ICONS.play()}</div>
                                    <div class="tm-video-meta">
                                        <div class="tm-video-name">${escapeHtml(p.videoTitle)}</div>
                                        <div class="tm-video-sub">${escapeHtml(p.videoMeta || "personal > jana_demo")}</div>
                                    </div>
                                    <span style="color:#b5b5be;display:inline-flex;gap:8px;">${ICONS.openWin()}${ICONS.dots()}</span>
                                </div>
                                <div class="tm-video-canvas">
                                    <div class="tm-video-play">${ICONS.play()}</div>
                                </div>
                            </div>
                        ` : ""}
                        ${reactions.length ? `
                            <div class="tm-reactions" style="margin-top:10px;padding-left:0;">
                                ${reactions.map((r) => `<button class="tm-reaction-pill" data-react="${escapeHtml(key)}" data-emoji="${escapeHtml(r.emoji)}">${escapeHtml(r.emoji)} ${r.count}</button>`).join("")}
                            </div>
                        ` : ""}
                    </div>
                    ${replies.length ? `
                        <div class="tm-post-replies">
                            ${replies.map((r) => `
                                <div class="tm-post-reply-item">
                                    <span class="tm-mini-avatar">${escapeHtml(getInitials(r.author))}</span>
                                    <div>
                                        <div><strong>${escapeHtml(r.author)}</strong> <span class="tm-muted">${escapeHtml(r.time || "Právě teď")}</span></div>
                                        <div>${formatMessageText(r.text)}</div>
                                    </div>
                                </div>
                            `).join("")}
                        </div>
                    ` : ""}
                    ${inlineOpen ? `
                        <div class="tm-post-reply-compose" data-stop-prop="1">
                            <input type="text" id="tm-inline-reply-inp" value="${escapeHtml(this.state.inlineReplyDraft)}" placeholder="Odpovědět ve vlákně...">
                            <button class="tm-btn-purple" id="tm-inline-reply-send">${ICONS.send()} Odeslat</button>
                            <button class="tm-icon-btn" id="tm-inline-reply-cancel" title="Zavřít">${ICONS.close()}</button>
                        </div>
                    ` : `
                        <div class="tm-post-reply-bar" data-reply="${escapeHtml(key)}">
                            ${ICONS.reply()} Odpovědět ve vlákně
                        </div>
                    `}
                </article>
            `;
        },

        renderChatMessage(chatId, m, mi) {
            const s = this.state;
            const key = chatId + "|" + mi;
            const editing = s.editKey === key;
            const reactions = normalizeReactions(m.reactions);

            return `
                <div class="tm-chat-row ${m.mine ? "mine" : ""}" data-ctx-type="msg" data-ctx-id="${escapeHtml(key)}">
                    ${!m.mine ? `<span class="tm-mini-avatar">${escapeHtml(getInitials(m.author))}</span>` : ""}
                    <div class="tm-chat-col">
                        <div class="tm-msg-meta">
                            ${!m.mine ? `<span>${escapeHtml(m.author)}</span>` : ""}
                            <span>${escapeHtml(m.time)}</span>
                            ${m.edited ? `<span class="tm-msg-edited">Upraveno</span>` : ""}
                            ${m.pinned ? `<span title="Připnuto">${ICONS.pin()}</span>` : ""}
                            ${m.saved ? `<span title="Uloženo">${ICONS.bookmark()}</span>` : ""}
                            ${m.mine ? `<span class="tm-seen-ico" title="Přečteno">${ICONS.checkDouble()}</span>` : ""}
                        </div>

                        <div class="tm-hover-bar">
                            ${["👍", "❤️", "😂", "😮"].map((e) => `<button class="tm-hb-btn" data-react="${escapeHtml(key)}" data-emoji="${e}" title="Reagovat ${e}">${e}</button>`).join("")}
                            <span class="tm-hb-sep"></span>
                            <button class="tm-hb-btn" data-reply="${escapeHtml(key)}" title="Odpovědět">${ICONS.reply()}</button>
                            ${m.mine ? `<button class="tm-hb-btn" data-edit-open="${escapeHtml(key)}" title="Upravit">${ICONS.edit()}</button>` : ""}
                            <button class="tm-hb-btn" data-dots-type="msg" data-dots-id="${escapeHtml(key)}" title="Další možnosti">${ICONS.dots()}</button>
                        </div>

                        ${editing ? `
                            <div class="tm-edit-box" data-stop-prop="1">
                                <input id="tm-edit-inp" value="${escapeHtml(m.text)}">
                                <div class="tm-edit-actions">
                                    <button class="tm-btn-dark" data-edit-cancel="1">Zrušit</button>
                                    <button class="tm-btn-purple" data-edit-save="${escapeHtml(key)}">Uložit</button>
                                </div>
                            </div>
                        ` : `
                            <div class="tm-chat-bubble ${m.pinned ? "is-pinned" : ""}">
                                ${m.quote ? `<div class="tm-quote-preview"><strong>${escapeHtml(m.quote.author)}:</strong> ${escapeHtml(m.quote.text)}</div>` : ""}
                                ${formatMessageText(m.text)}
                                ${m.file ? `
                                    <div class="tm-file-card">
                                        <span class="tm-file-card-icon ${m.file.type === "doc" ? "doc" : m.file.type === "ppt" ? "ppt" : ""}">${m.file.type === "xls" ? "X" : m.file.type === "ppt" ? "P" : "W"}</span>
                                        <div>
                                            <div style="font-weight:600;font-size:12.5px;">${escapeHtml(m.file.name)}</div>
                                            <div class="tm-muted" style="font-size:11px;">OneDrive · Sdíleno</div>
                                        </div>
                                    </div>
                                ` : ""}
                            </div>
                        `}

                        ${reactions.length ? `
                            <div class="tm-reactions">
                                ${reactions.map((r) => `<button class="tm-reaction-pill" data-react="${escapeHtml(key)}" data-emoji="${escapeHtml(r.emoji)}">${escapeHtml(r.emoji)} ${r.count}</button>`).join("")}
                            </div>
                        ` : ""}
                    </div>
                </div>
            `;
        },

        renderSavedList() {
            const saved = this.state.savedMessages || [];
            if (!saved.length) return `<div class="tm-empty-tab">Zatím nemáte uložené žádné zprávy.</div>`;
            return `<div class="tm-saved-list">${saved.map((m, i) => `
                <div class="tm-saved-item">
                    <div>
                        <div class="tm-saved-meta">${escapeHtml(m.author)} · ${escapeHtml(m.time)} · ${escapeHtml(m.chatName)}</div>
                        <div>${formatMessageText(m.text)}</div>
                    </div>
                    <button class="tm-link-btn" data-unsave="${i}">Odebrat</button>
                </div>
            `).join("")}</div>`;
        },

        renderSharedTab() {
            const files = this.state.files || [];
            return `
                <div class="tm-shared-list">
                    <div class="tm-shared-head">
                        <strong>Sdílené soubory (${files.length})</strong>
                        <button class="tm-btn-purple" id="tm-share-file">${ICONS.share()} Sdílet soubor z OneDrive</button>
                    </div>
                    ${files.map((f) => `
                        <div class="tm-shared-item">
                            <div style="display:flex;align-items:center;gap:10px;">
                                <span class="tm-file-card-icon ${f.type === "doc" ? "doc" : f.type === "ppt" ? "ppt" : ""}">${f.type === "xls" ? "X" : f.type === "ppt" ? "P" : "W"}</span>
                                <div>
                                    <div style="font-weight:600;">${escapeHtml(f.name)}</div>
                                    <div class="tm-muted" style="font-size:11px;">${escapeHtml(f.location)} · ${escapeHtml(f.owner)}</div>
                                </div>
                            </div>
                            <button class="tm-btn-dark" data-attach-file="${escapeHtml(f.id)}">Odeslat do chatu</button>
                        </div>
                    `).join("")}
                </div>
            `;
        },

        renderCalendarView() {
            const s = this.state;
            const days = [
                { num: 12, lbl: "Po", icon: "home", ho: "9 říj › Home Office (SAP)" },
                { num: 13, lbl: "Út", icon: "home", ho: "Home Office (SAP)" },
                { num: 14, lbl: "St", icon: "home", ho: "Home Office (SAP)" },
                { num: 15, lbl: "Čt", icon: "office", ho: "" },
                { num: 16, lbl: "Pá", icon: "home", today: true, ho: "Home Office (SAP)" },
                { num: 17, lbl: "So", icon: "home", ho: "" },
                { num: 18, lbl: "Ne", icon: "home", ho: "21 říj ›" }
            ];
            const hours = ["08:00", "09:00", "10:00", "11:00", "12:00", "13:00", "14:00", "15:00", "16:00", "17:00", "18:00", "19:00"];
            const weeks = [
                { wk: 40, days: [[28, 1], [29, 1], [30, 1], [1, 0], [2, 0], [3, 0], [4, 0]] },
                { wk: 41, days: [[5, 0], [6, 0], [7, 0], [8, 0], [9, 0], [10, 0], [11, 0]] },
                { wk: 42, active: true, days: [[12, 0], [13, 0], [14, 0], [15, 0], [16, 0, true], [17, 0], [18, 0]] },
                { wk: 43, days: [[19, 0], [20, 0], [21, 0], [22, 0], [23, 0], [24, 0], [25, 0]] },
                { wk: 44, days: [[26, 0], [27, 0], [28, 0], [29, 0], [30, 0], [31, 0], [1, 1]] }
            ];
            const visibleEvents = s.events.filter((ev) => s.activeCalendars[ev.cal]);

            return `
                <aside class="tm-list-pane ${s.paneCollapsed ? "collapsed" : ""}" style="width:236px;padding:12px;">
                    <h2 style="font-size:18px;margin:0 0 10px;">Kalendář</h2>
                    <div class="tm-mini-cal">
                        <div class="tm-mini-cal-head">
                            <span>říjen 2026</span>
                            <span class="tm-muted">${ICONS.chevDown()}</span>
                        </div>
                        <div class="tm-mini-cal-grid">
                            <span></span>
                            ${["P", "Ú", "S", "Č", "P", "S", "N"].map((d) => `<span class="tm-mc-dow">${d}</span>`).join("")}
                            ${weeks.map((w) => `
                                <span class="tm-mc-wk">${w.wk}</span>
                                ${w.days.map(([num, isOther, isToday], di) => `
                                    <span class="tm-mc-day ${isOther ? "other" : ""} ${w.active ? "wk-active" : ""} ${w.active && di === 0 ? "wk-start" : ""} ${w.active && di === 6 ? "wk-end" : ""} ${isToday ? "today" : ""}">${num}</span>
                                `).join("")}
                            `).join("")}
                        </div>
                    </div>
                    <div style="font-size:11.5px;color:#9ba3b2;font-weight:600;margin-bottom:6px;">Moje kalendáře</div>
                    <div class="tm-cal-check-row" data-toggle-cal="personal">
                        <span class="tm-cal-dot ${s.activeCalendars.personal ? "checked" : ""}">${s.activeCalendars.personal ? "✓" : ""}</span>
                        <span>Kalendář</span>
                    </div>
                    <div class="tm-cal-check-row" data-toggle-cal="company">
                        <span class="tm-cal-dot blue ${s.activeCalendars.company ? "checked" : ""}">${s.activeCalendars.company ? "✓" : ""}</span>
                        <span>Firemní akce</span>
                    </div>
                </aside>

                <section class="tm-cal-grid-wrap">
                    <div class="tm-cal-toolbar">
                        <div style="display:flex;align-items:center;gap:10px;">
                            <button class="tm-btn-dark" id="tm-cal-today">Dnes</button>
                            <span style="display:inline-flex;gap:2px;color:#9ba0ad;">${ICONS.chevLeft()}${ICONS.chevRight()}</span>
                            <strong style="font-size:13.5px;">12. – 18. říjen 2026 (42. týden)</strong>
                        </div>
                        <div style="display:flex;align-items:center;gap:8px;">
                            <span class="tm-btn-dark">Týden</span>
                            <button class="tm-btn-dark" id="tm-cal-meet-now">${ICONS.video()} Okamžitá schůzka</button>
                            <button class="tm-btn-purple" id="tm-cal-new-event">${ICONS.plus()} Nové</button>
                        </div>
                    </div>
                    <div class="tm-cal-week-wrap">
                        <div class="tm-cal-week">
                            <div class="tm-cal-corner"></div>
                            ${days.map((d) => `
                                <div class="tm-cal-day-head ${d.today ? "today" : ""}">
                                    <div>
                                        <div class="tm-cal-day-num">${d.num}</div>
                                        <div class="tm-cal-day-lbl">${d.lbl}</div>
                                    </div>
                                    <span class="tm-cal-day-ico">${d.icon === "office" ? ICONS.office() : ICONS.home()}</span>
                                </div>
                            `).join("")}

                            <div class="tm-cal-allday-lbl"></div>
                            ${days.map((d) => `
                                <div class="tm-cal-allday-cell">
                                    ${d.ho ? `<div class="tm-cal-ho-strip">${escapeHtml(d.ho)}</div>` : ""}
                                </div>
                            `).join("")}

                            ${hours.map((h) => `
                                <div class="tm-cal-hour-lbl">${h}</div>
                                ${days.map((d, dIdx) => {
                                    const slotEvents = visibleEvents.filter((ev) => ev.dayIdx === dIdx && ev.hour === h);
                                    const isNow = d.today && h === "18:00";
                                    return `
                                        <div class="tm-cal-slot ${d.today ? "today-col" : ""}" data-cal-slot="${escapeHtml(d.lbl + " " + d.num + ".10. " + h)}">
                                            ${isNow ? `<div class="tm-cal-now-line"><span class="tm-cal-now-dot"></span></div>` : ""}
                                            ${slotEvents.map((ev) => `
                                                <div class="tm-cal-event ${ev.cal === "company" ? "company" : ""}" data-ev-id="${escapeHtml(ev.id)}" style="height:${ev.duration * 42}px;">
                                                    <strong>${escapeHtml(ev.title)}</strong><br>${escapeHtml(ev.hour)}
                                                </div>
                                            `).join("")}
                                        </div>
                                    `;
                                }).join("")}
                            `).join("")}
                        </div>
                    </div>
                </section>
            `;
        },

        renderCallsView() {
            const calls = [
                { name: "Tomáš Příkladný", dir: "Příchozí", time: "Dnes 11:20", dur: "14:08" },
                { name: "Pavla Příkladová", dir: "Odchozí", time: "Včera 15:42", dur: "06:33" },
                { name: "Zbyněk Vzorový", dir: "Zmeškaný", time: "Po 09:10", dur: "—" }
            ];
            return `
                <div class="tm-simple-view">
                    <div style="display:flex;justify-content:space-between;align-items:center;">
                        <h2 style="margin:0;">Hovory</h2>
                        <button class="tm-btn-purple" id="tm-cal-meet-now">${ICONS.video()} Okamžitá schůzka</button>
                    </div>
                    <div class="tm-simple-grid">
                        ${calls.map((c) => `
                            <div class="tm-info-card">
                                <div style="display:flex;align-items:center;gap:10px;">
                                    <span class="tm-mini-avatar lg">${escapeHtml(getInitials(c.name))}</span>
                                    <div>
                                        <strong>${escapeHtml(c.name)}</strong>
                                        <div class="tm-muted">${escapeHtml(c.dir)} · ${escapeHtml(c.time)}</div>
                                    </div>
                                </div>
                                <div class="tm-muted" style="font-size:11.5px;">Délka: ${escapeHtml(c.dur)}</div>
                            </div>
                        `).join("")}
                    </div>
                </div>
            `;
        },

        renderLoopView() {
            return `
                <div class="tm-simple-view">
                    <h2 style="margin:0;">Microsoft Loop</h2>
                    <div class="tm-simple-grid">
                        <div class="tm-info-card"><strong>Zápis z porady Q2</strong><span class="tm-muted">Naposledy upraveno před 18 min</span></div>
                        <div class="tm-info-card"><strong>Projektová nástěnka</strong><span class="tm-muted">Sdíleno s týmem Projekty</span></div>
                        <div class="tm-info-card"><strong>Check-list vydání</strong><span class="tm-muted">5 úkolů zbývá</span></div>
                    </div>
                </div>
            `;
        },

        renderPlannerView() {
            return `
                <div class="tm-simple-view">
                    <h2 style="margin:0;">Planner – Moje úkoly</h2>
                    <div class="tm-simple-grid">
                        <div class="tm-info-card"><strong>Zkontrolovat Rozpocet_2026.xlsx</strong><span class="tm-muted">Termín: Pátek 23. 10.</span></div>
                        <div class="tm-info-card"><strong>Připnout zprávu v kanálu Projekty</strong><span class="tm-muted">Priorita: Vysoká</span></div>
                        <div class="tm-info-card"><strong>Připravit PowerPoint Live</strong><span class="tm-muted">Školení M365</span></div>
                    </div>
                </div>
            `;
        },

        renderContextMenu() {
            const cm = this.state.contextMenu;
            let items = [];

            if (cm.targetType === "header_chat" || cm.targetType === "header_channel") {
                items = [
                    { act: "open_window", ico: ICONS.openWin(), label: "Otevřít v novém okně", shortcut: "Ctrl+O" },
                    { act: "schedule_meeting", ico: ICONS.calendar(), label: "Naplánovat schůzku" },
                    { act: "share_screen_hdr", ico: ICONS.share(), label: "Sdílení obrazovky", shortcut: "Ctrl+Shift+E" },
                    { div: true },
                    { act: "mark_unread", ico: ICONS.mailUnread(), label: "Označit jako nepřečtené" },
                    { act: "move_section", ico: ICONS.star(), label: "Přejít do oddílu", hasSub: true },
                    { act: "remove_section", ico: ICONS.close(), label: "Odebrat z oddílu" },
                    { act: "mute", ico: ICONS.bellOff(), label: "Ztlumit" },
                    { act: "notif_settings", ico: ICONS.bellSm(), label: "Nastavení oznámení" },
                    { act: "copy_link", ico: ICONS.link(), label: "Kopírovat odkaz" },
                    { div: true },
                    { act: "hide", ico: ICONS.eyeOff(), label: "Opustit", danger: true }
                ];
            } else if (cm.targetType === "chat") {
                items = [
                    { act: "open_window", ico: ICONS.openWin(), label: "Otevřít v novém okně" },
                    { div: true },
                    { act: "mark_unread", ico: ICONS.mailUnread(), label: "Označit jako nepřečtené" },
                    { act: "move_section", ico: ICONS.star(), label: "Přejít do oddílu", hasSub: true },
                    { act: "remove_section", ico: ICONS.close(), label: "Odebrat z oddílu" },
                    { act: "mute", ico: ICONS.bellOff(), label: "Ztlumit" },
                    { act: "notif_settings", ico: ICONS.bellSm(), label: "Nastavení oznámení" },
                    { act: "copy_link", ico: ICONS.link(), label: "Kopírovat odkaz" },
                    { div: true },
                    { act: "hide", ico: ICONS.eyeOff(), label: "Skrýt" }
                ];
            } else if (cm.targetType === "channel") {
                items = [
                    { act: "open_window", ico: ICONS.openWin(), label: "Otevřít v novém okně" },
                    { div: true },
                    { act: "mark_unread", ico: ICONS.mailUnread(), label: "Označit jako nepřečtené" },
                    { act: "mute", ico: ICONS.bellOff(), label: "Ztlumit" },
                    { act: "notif_settings", ico: ICONS.bellSm(), label: "Nastavení oznámení" },
                    { act: "manage_apps", ico: ICONS.appsPlus(), label: "Spravovat aplikace" },
                    { act: "workflows", ico: ICONS.workflow(), label: "Pracovní postupy" },
                    { act: "copy_link", ico: ICONS.link(), label: "Kopírovat odkaz" },
                    { div: true },
                    { act: "hide", ico: ICONS.eyeOff(), label: "Skrýt" }
                ];
            } else if (cm.targetType === "team") {
                items = [
                    { act: "manage_members", ico: ICONS.people(), label: "Správa členů týmu" },
                    { act: "notif_settings", ico: ICONS.bellSm(), label: "Nastavení oznámení" },
                    { act: "copy_link", ico: ICONS.link(), label: "Kopírovat odkaz" },
                    { div: true },
                    { act: "hide", ico: ICONS.eyeOff(), label: "Opustit tým", danger: true }
                ];
            } else if (cm.targetType === "notif") {
                items = [
                    { act: "notif_settings", ico: ICONS.bellSm(), label: "Nastavení oznámení" },
                    { act: "notif_mute_all", ico: ICONS.bellOff(), label: "Ztlumit všechna oznámení" }
                ];
            } else if (cm.targetType === "activity") {
                items = [
                    { act: "act_toggle_read", ico: ICONS.mailUnread(), label: "Označit jako přečtené / nepřečtené" },
                    { act: "act_jump", ico: ICONS.openWin(), label: "Přejít na kanál" },
                    { div: true },
                    { act: "notif_settings", ico: ICONS.bellSm(), label: "Nastavení oznámení" }
                ];
            } else if (cm.targetType === "msg" || cm.targetType === "post") {
                const found = this.findMessage(cm.targetId);
                const isPinned = !!found?.obj?.pinned;
                const isMine = found?.type === "channel" ? (found.obj.author === "Já" || true) : !!found?.obj?.mine;
                items = [
                    { act: "pin_msg", ico: ICONS.pin(), label: isPinned ? "Odepnout" : "Připnout" },
                    { act: "save_msg", ico: ICONS.bookmark(), label: "Uložit tuto zprávu" },
                    ...(isMine ? [{ act: "edit_msg", ico: ICONS.edit(), label: "Upravit" }] : []),
                    { act: "thread_reply", ico: ICONS.reply(), label: "Odpovědět ve vlákně" },
                    { act: "mark_unread", ico: ICONS.mailUnread(), label: "Označit jako nepřečtené" },
                    { act: "copy_link", ico: ICONS.link(), label: "Kopírovat odkaz" },
                    ...(isMine ? [{ div: true }, { act: "delete_msg", ico: ICONS.trash(), label: "Smazat", danger: true }] : [])
                ];
            }

            const subX = Math.min(cm.x + 252, window.innerWidth - 210);

            return `
                <div class="tm-ctx-popup" style="left:${cm.x}px;top:${cm.y}px;" data-stop-prop="1">
                    ${items.map((it) => {
                        if (it.div) return `<div class="tm-ctx-divider"></div>`;
                        return `
                            <div class="tm-ctx-item ${it.danger ? "danger" : ""}" data-ctx-action="${it.act}">
                                ${it.ico || ""}
                                <span class="tm-ctx-item-label">${escapeHtml(it.label)}</span>
                                ${it.shortcut ? `<span class="tm-ctx-shortcut">${escapeHtml(it.shortcut)}</span>` : ""}
                                ${it.hasSub ? ICONS.chevRight() : ""}
                            </div>
                        `;
                    }).join("")}
                </div>
                ${cm.submenu === "sections" ? `
                    <div class="tm-ctx-submenu" style="left:${subX}px;top:${Math.min(cm.y + 80, window.innerHeight - 180)}px;" data-stop-prop="1">
                        <div class="tm-ctx-item" data-move-to-section="favorites">${ICONS.star()}<span class="tm-ctx-item-label">Oblíbené</span></div>
                        <div class="tm-ctx-item" data-move-to-section="chats">${ICONS.chatSm()}<span class="tm-ctx-item-label">Chaty</span></div>
                        <div class="tm-ctx-divider"></div>
                        <div class="tm-ctx-item" data-move-to-section="new">${ICONS.plus()}<span class="tm-ctx-item-label">Nový oddíl…</span></div>
                    </div>
                ` : ""}
            `;
        },

        renderNotifModal() {
            const nm = this.state.notifModal;
            const opts = [
                { id: "all", title: "Všechny aktivity", desc: "Zobrazovat oznámení pro všechny nové příspěvky, odpovědi a zmínky." },
                { id: "off", title: "Vypnuto", desc: "Žádná oznámení kromě přímých odpovědí a @zmínek." },
                { id: "custom", title: "Vlastní", desc: "Vybrat přesně, která upozornění mají chodit do kanálu a jako banner." }
            ];
            return `
                <div class="tm-modal-backdrop" id="tm-notif-backdrop">
                    <div class="tm-modal-card" style="width:430px;max-width:92%;" data-stop-prop="1">
                        <div class="tm-modal-head">
                            <h3>Nastavení oznámení – ${escapeHtml(nm.targetName)}</h3>
                            <button class="tm-icon-btn" id="tm-notif-close">${ICONS.close()}</button>
                        </div>
                        <div style="padding:16px 18px;">
                            ${opts.map((o) => `
                                <div class="tm-notif-opt ${nm.mode === o.id ? "selected" : ""}" data-notif-mode="${o.id}">
                                    <span class="tm-radio-dot" style="margin-top:2px;"></span>
                                    <div>
                                        <strong>${escapeHtml(o.title)}</strong>
                                        <small>${escapeHtml(o.desc)}</small>
                                    </div>
                                </div>
                            `).join("")}
                            <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:14px;">
                                <button class="tm-btn-dark" id="tm-notif-cancel">Zrušit</button>
                                <button class="tm-btn-purple" id="tm-notif-save">Uložit</button>
                            </div>
                        </div>
                    </div>
                </div>
            `;
        },

        renderNewChatModal() {
            return `
                <div class="tm-modal-backdrop" id="tm-newchat-backdrop">
                    <div class="tm-modal-card" style="width:420px;max-width:92%;" data-stop-prop="1">
                        <div class="tm-modal-head">
                            <h3>Nový chat</h3>
                            <button class="tm-icon-btn" id="tm-newchat-close">${ICONS.close()}</button>
                        </div>
                        <div style="padding:16px 18px;display:flex;flex-direction:column;gap:12px;">
                            <input type="text" class="tm-input-line" id="tm-newchat-name" placeholder="Jméno kolegy nebo název skupiny">
                            <div style="display:flex;justify-content:flex-end;gap:8px;">
                                <button class="tm-btn-dark" id="tm-newchat-cancel">Zrušit</button>
                                <button class="tm-btn-purple" id="tm-newchat-create">Začít chat</button>
                            </div>
                        </div>
                    </div>
                </div>
            `;
        },

        renderEventDetailModal() {
            const ev = this.state.events.find((x) => x.id === this.state.eventDetailId);
            if (!ev) return "";
            return `
                <div class="tm-modal-backdrop" id="tm-evdetail-backdrop">
                    <div class="tm-modal-card" style="width:390px;max-width:92%;" data-stop-prop="1">
                        <div class="tm-modal-head">
                            <h3>${escapeHtml(ev.title)}</h3>
                            <button class="tm-icon-btn" id="tm-evdetail-close">${ICONS.close()}</button>
                        </div>
                        <div style="padding:16px 18px;display:flex;flex-direction:column;gap:10px;">
                            <div class="tm-muted">Čas: ${escapeHtml(ev.hour)} (délka ${ev.duration} hod.)</div>
                            <div>${escapeHtml(ev.desc || "Schůzka v Microsoft Teams.")}</div>
                            <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:8px;">
                                <button class="tm-btn-dark" id="tm-evdetail-close2">Zavřít</button>
                                <button class="tm-btn-purple" id="tm-evdetail-join">${ICONS.video()} Připojit se</button>
                            </div>
                        </div>
                    </div>
                </div>
            `;
        },

        renderNewEventModal() {
            const s = this.state;
            const tlHours = ["14", "15", "16", "17", "18", "19", "20", "21"];
            return `
                <div class="tm-modal-backdrop" id="tm-event-backdrop">
                    <div class="tm-event-modal" data-stop-prop="1">
                        <div class="tm-event-top">
                            <div style="display:flex;gap:8px;align-items:center;">
                                <strong>Nová událost</strong>
                            </div>
                            <div style="display:flex;gap:6px;">
                                <button class="tm-icon-btn" id="tm-close-event" title="Zavřít">${ICONS.close()}</button>
                            </div>
                        </div>

                        <div class="tm-event-toolbar">
                            <button class="tm-btn-purple" id="tm-save-event">${ICONS.send()} Poslat / Uložit</button>
                            <button class="tm-btn-dark ${s.eventTab === "details" ? "active" : ""}" data-ev-tab="details">${ICONS.calendar()} Událost</button>
                            <button class="tm-btn-dark ${s.eventTab === "scheduler" ? "active" : ""}" data-ev-tab="scheduler">${ICONS.planner()} Plánovač</button>
                            <button class="tm-btn-dark ${s.eventTab === "poll" ? "active" : ""}" data-ev-tab="poll">${ICONS.notes()} Anketa</button>
                        </div>

                        <div class="tm-event-body">
                            ${s.eventTab === "scheduler" ? `
                                <div class="tm-event-form">
                                    <div class="tm-scheduler-wrap">
                                        <div style="display:flex;justify-content:space-between;align-items:center;">
                                            <strong style="font-size:13.5px;">Středa 21. říjen 2026 — Plánovač dostupnosti</strong>
                                            <span class="tm-muted">${s.selectedFreeSlot ? "Vybraný čas: <strong>" + escapeHtml(s.selectedFreeSlot) + " – 11:30</strong>" : "Klikněte na modře ohraničený volný slot 11:00"}</span>
                                        </div>
                                        <table class="tm-scheduler-table">
                                            <thead>
                                                <tr>
                                                    <th>Účastník</th>
                                                    <th>10:00 – 11:00</th>
                                                    <th>11:00 – 11:30</th>
                                                    <th>12:00 – 13:00</th>
                                                    <th>13:00 – 14:00</th>
                                                </tr>
                                            </thead>
                                            <tbody>
                                                <tr>
                                                    <td><strong>Jana Testovací (Vy)</strong><div class="tm-muted" style="font-size:10.5px;">Organizátor</div></td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                    <td class="tm-slot-free ${s.selectedFreeSlot === "11:00" ? "selected" : ""}" data-pick-slot="11:00">K dispozici</td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                </tr>
                                                <tr>
                                                    <td><strong>Pavla Příkladová</strong><div class="tm-muted" style="font-size:10.5px;">K dispozici v 11:00</div></td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                    <td class="tm-slot-free ${s.selectedFreeSlot === "11:00" ? "selected" : ""}" data-pick-slot="11:00">K dispozici</td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                </tr>
                                                <tr>
                                                    <td><strong>Zbyněk Vzorový</strong><div class="tm-muted" style="font-size:10.5px;">K dispozici v 11:00</div></td>
                                                    <td class="tm-slot-busy">Nemám čas</td>
                                                    <td class="tm-slot-free ${s.selectedFreeSlot === "11:00" ? "selected" : ""}" data-pick-slot="11:00">K dispozici</td>
                                                    <td class="tm-slot-tentative">Nezávazně</td>
                                                    <td class="tm-slot-oof">Mimo kancelář</td>
                                                </tr>
                                            </tbody>
                                        </table>
                                        <div class="tm-sched-legend">
                                            <span class="tm-leg-item"><span class="tm-leg-box" style="background:#9c2b35;"></span> Nemám čas</span>
                                            <span class="tm-leg-item"><span class="tm-leg-box" style="background:#555562;"></span> Nezávazně</span>
                                            <span class="tm-leg-item"><span class="tm-leg-box" style="background:#6b2b7a;"></span> Mimo kancelář</span>
                                            <span class="tm-leg-item"><span class="tm-leg-box" style="background:#7f85f5;"></span> Doporučený volný čas</span>
                                        </div>
                                    </div>
                                </div>
                            ` : `
                                <div class="tm-event-form">
                                    <div class="tm-ev-row">
                                        <span class="tm-ev-row-ico">${ICONS.compose()}</span>
                                        <input type="text" class="tm-input-line tm-input-title" id="tm-ev-title" placeholder="Přidat název" value="${escapeHtml(s.eventTitle)}">
                                    </div>
                                    <div class="tm-ev-row">
                                        <span class="tm-ev-row-ico">${ICONS.people()}</span>
                                        <div class="tm-chip-list">
                                            <span class="tm-attendee-chip">
                                                <span class="tm-mini-avatar" style="width:20px;height:20px;font-size:9px;">PP</span>
                                                <span>Pavla Příkladová <span class="tm-chip-status busy">· Není k dispozici</span></span>
                                            </span>
                                            <span class="tm-attendee-chip">
                                                <span class="tm-mini-avatar" style="width:20px;height:20px;font-size:9px;background:#2d7a47;">ZV</span>
                                                <span>Zbyněk Vzorový <span class="tm-chip-status free">· K dispozici</span></span>
                                            </span>
                                        </div>
                                    </div>

                                    ${s.eventTab === "details" ? `
                                        <div class="tm-ev-row">
                                            <span class="tm-ev-row-ico">${ICONS.timer()}</span>
                                            <input type="text" class="tm-input-line" value="${escapeHtml(s.eventDayLabel + (s.selectedFreeSlot ? "  |  " + s.selectedFreeSlot + " – 11:30" : "  |  18:35 – 19:00"))}" readonly>
                                            <button class="tm-btn-dark" data-ev-tab="scheduler">${ICONS.planner()} Plánovač</button>
                                        </div>
                                        <div class="tm-ev-row">
                                            <span class="tm-ev-row-ico">${ICONS.office()}</span>
                                            <input type="text" class="tm-input-line" placeholder="Přidat místnost nebo polohu">
                                        </div>
                                        <div class="tm-ev-row">
                                            <span class="tm-ev-row-ico">${ICONS.video()}</span>
                                            <div class="tm-switch ${s.eventTeamsToggle ? "on" : ""}" id="tm-ev-teams-toggle"></div>
                                            <span style="font-size:12.5px;">Teams schůzka</span>
                                        </div>
                                        <textarea class="tm-input-line" style="min-height:140px;resize:none;margin-left:34px;" placeholder="Přidat agendu a popis schůzky..."></textarea>
                                    ` : `
                                        <div style="margin-left:34px;">
                                            <p class="tm-muted" style="margin:0 0 8px;">Vytvořte anketu, abyste našli nejlepší čas pro schůzku:</p>
                                            ${s.pollOptions.map((opt) => `
                                                <div class="tm-poll-opt">
                                                    <span>${escapeHtml(opt.label)}</span>
                                                    <span class="tm-muted" style="color:#92c353;">${ICONS.people()} ${escapeHtml(opt.votes)}</span>
                                                </div>
                                            `).join("")}
                                            <button class="tm-btn-dark" id="tm-poll-add" style="margin-top:6px;">${ICONS.plus()} Přidat novou možnost</button>
                                        </div>
                                    `}
                                </div>

                                <aside class="tm-ev-side">
                                    <div class="tm-ev-side-head">
                                        <span>Pá, 16. říj, 2026</span>
                                        <span class="tm-muted">42. týden</span>
                                    </div>
                                    <div class="tm-ev-timeline">
                                        ${tlHours.map((h) => `
                                            <div class="tm-tl-row">
                                                <span class="tm-tl-hour">${h}</span>
                                                <div class="tm-tl-slot">
                                                    ${h === "18" ? `<div class="tm-tl-block">${s.eventTab === "poll" ? "18:35 – 19:00 Nemáte čas vy a 1 další" : "18:35 – 19:00"}</div>` : ""}
                                                </div>
                                            </div>
                                        `).join("")}
                                    </div>
                                    <div class="tm-ev-side-avatars">
                                        <span class="tm-mini-avatar" title="Jana Testovací">JT</span>
                                        <span class="tm-mini-avatar" title="Pavla Příkladová" style="background:#7a2e3a;">PP</span>
                                        <span class="tm-mini-avatar" title="Zbyněk Vzorový" style="background:#2d7a47;">ZV</span>
                                    </div>
                                </aside>
                            `}
                        </div>
                    </div>
                </div>
            `;
        },

        renderMeetNowPopup() {
            return `
                <div class="tm-modal-backdrop" id="tm-meetnow-backdrop">
                    <div class="tm-modal-card" style="width:420px;max-width:92%;padding:20px;" data-stop-prop="1">
                        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:14px;">
                            <h3 style="margin:0;font-size:16px;">Okamžité zahájení schůzky</h3>
                            <button class="tm-icon-btn" id="tm-close-meetnow">${ICONS.close()}</button>
                        </div>
                        <label style="font-size:12px;color:#b5bcc7;">Název schůzky</label>
                        <input type="text" class="tm-input-line" id="tm-meetnow-title" style="width:100%;margin:6px 0 18px;" value="${escapeHtml(this.state.meetingName)}">
                        <div style="display:flex;gap:10px;justify-content:center;">
                            <button class="tm-btn-purple" id="tm-go-lobby">${ICONS.video()} Zahájit schůzku</button>
                            <button class="tm-btn-dark" id="tm-copy-meet-link">${ICONS.link()} Získat odkaz ke sdílení</button>
                        </div>
                    </div>
                </div>
            `;
        },

        renderMembersModal() {
            const s = this.state;
            const team = s.teamsList.find((t) => t.id === s.membersTeamId);
            const members = (s.teamMembers && s.teamMembers[s.membersTeamId]) || [];
            return `
                <div class="tm-modal-backdrop" id="tm-members-backdrop">
                    <div class="tm-modal-card" style="width:440px;max-width:92%;" data-stop-prop="1">
                        <div class="tm-modal-head">
                            <h3>Správa členů: ${escapeHtml(team ? team.name : "")}</h3>
                            <button class="tm-icon-btn" data-close-overlay="members">${ICONS.close()}</button>
                        </div>
                        <div style="padding:14px 18px;">
                            ${members.map((m, i) => `
                                <div class="tm-member-row">
                                    <div style="display:flex;align-items:center;gap:9px;">
                                        <span class="tm-mini-avatar">${escapeHtml(getInitials(m.name))}</span>
                                        <div>
                                            <div style="font-weight:600;">${escapeHtml(m.name)}</div>
                                            <span class="tm-role-badge ${m.role === "vlastník" ? "owner" : "member"}">${m.role === "vlastník" ? "Vlastník" : "Člen"}</span>
                                        </div>
                                    </div>
                                    <button class="tm-btn-dark" data-member-role="${i}">
                                        ${m.role === "vlastník" ? "Změnit na Člen" : "Změnit na Vlastník"}
                                    </button>
                                </div>
                            `).join("")}
                        </div>
                    </div>
                </div>
            `;
        },

        renderMeetingStage() {
            const s = this.state;

            if (s.meetingPhase === "lobby") {
                const audioOpts = [
                    { id: "computer", label: "Zvuk počítače" },
                    { id: "phone", label: "Zvuk telefonu" },
                    { id: "room", label: "Zvuk místnosti" },
                    { id: "none", label: "Nepoužívat zvuk" }
                ];
                return `
                    <div class="tm-meeting-stage">
                        <div class="tm-meeting-winbar">
                            <span>Připojení ke schůzce | ${escapeHtml(s.meetingName)}</span>
                            <button class="tm-icon-btn" id="tm-leave-call">${ICONS.close()}</button>
                        </div>
                        <div class="tm-lobby-body">
                            ${ICONS.teamsLogo()}
                            <h2 style="margin:0;font-size:20px;">Schůzka v Microsoft Teams</h2>
                            <input type="text" class="tm-input-line" id="tm-lobby-title" value="${escapeHtml(s.meetingName)}" style="width:260px;text-align:center;">
                            <div class="tm-lobby-cols">
                                <div class="tm-lobby-cam">
                                    <div class="tm-cam-preview ${s.camOn ? "" : "off"}">
                                        ${s.camOn ? ICONS.cameraPreview() : `<span class="tm-muted">Kamera je vypnutá</span>`}
                                    </div>
                                    <div class="tm-cam-controls">
                                        <div style="display:flex;align-items:center;gap:8px;">
                                            ${ICONS.video()}
                                            <div class="tm-switch ${s.camOn ? "on" : ""}" id="tm-lobby-cam-toggle"></div>
                                        </div>
                                        <span class="tm-muted">Efekty a avatary</span>
                                    </div>
                                </div>
                                <div class="tm-lobby-audio">
                                    ${audioOpts.map((opt) => `
                                        <div class="tm-audio-card ${s.lobbyAudioMode === opt.id ? "selected" : ""}" data-audio-mode="${opt.id}">
                                            <div class="tm-audio-radio">
                                                <span class="tm-radio-dot"></span>
                                                <span>${escapeHtml(opt.label)}</span>
                                            </div>
                                            ${opt.id === "computer" && s.lobbyAudioMode === "computer" ? `
                                                <div class="tm-audio-dev">
                                                    <div style="display:flex;justify-content:space-between;align-items:center;">
                                                        <span>${s.micOn ? ICONS.mic() : ICONS.micOff()} Mikrofon (Intel Smart Sound)</span>
                                                        <div class="tm-switch ${s.micOn ? "on" : ""}" id="tm-lobby-mic-toggle"></div>
                                                    </div>
                                                    <div>Reproduktory (Realtek Audio)</div>
                                                </div>
                                            ` : ""}
                                        </div>
                                    `).join("")}
                                    <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:8px;">
                                        <button class="tm-btn-dark" id="tm-leave-call2">Zrušit</button>
                                        <button class="tm-btn-purple" id="tm-join-active-call">Připojit se</button>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>
                `;
            }

            // Aktivní schůzka (11.jpg – 13.jpg)
            const assignedNames = new Set();
            s.breakoutRooms.forEach((r) => r.members.forEach((m) => assignedNames.add(m)));
            const unassigned = s.participants.filter((p) => !p.includes("Organizátor") && !assignedNames.has(p));

            return `
                <div class="tm-meeting-stage">
                    <div class="tm-meeting-winbar">
                        <span>${escapeHtml(s.meetingName)}</span>
                        <span>${ICONS.dots()}</span>
                    </div>
                    <div class="tm-meeting-bar">
                        <div class="tm-meet-status">
                            ${ICONS.shield()}
                            <span id="tm-meeting-clock">${formatMmSs(s.meetingElapsedSec)}</span>
                            ${s.isRecording ? `<span class="tm-rec-pill"><span class="tm-rec-dot"></span> Nahrává se</span>` : ""}
                            ${s.meetingTimerOn ? `<span class="tm-badge-count">Časovač 05:00</span>` : ""}
                        </div>

                        <div class="tm-meeting-controls">
                            <button class="tm-ctrl-btn ${s.micOn ? "active" : ""}" id="tm-ctrl-mic">${s.micOn ? ICONS.mic() : ICONS.micOff()}<span>Mikrofon ⌄</span></button>
                            <button class="tm-ctrl-btn ${s.camOn ? "active" : ""}" id="tm-ctrl-cam">${s.camOn ? ICONS.video() : ICONS.videoOff()}<span>Kamera ⌄</span></button>
                            <button class="tm-ctrl-btn ${s.meetingDropdown === "share" ? "active" : ""}" id="tm-meet-share">${ICONS.share()}<span>Sdílet</span></button>
                            <button class="tm-ctrl-btn ${s.handRaised ? "hand-on" : (s.meetingDropdown === "react" ? "active" : "")}" id="tm-ctrl-react">${ICONS.hand()}<span>Reagovat</span></button>
                            <button class="tm-ctrl-btn ${s.meetingChatOpen ? "active" : ""}" id="tm-ctrl-chat">${ICONS.chatSm()}<span>Chat</span></button>
                            <button class="tm-ctrl-btn ${s.peoplePanelOpen ? "active" : ""}" id="tm-ctrl-people">${ICONS.people()}<span>Lidé</span></button>
                            <button class="tm-ctrl-btn ${s.meetingDropdown === "controls" ? "active" : ""}" id="tm-ctrl-controls">${ICONS.shieldCheck()}<span>Ovládací prvky</span></button>
                            <button class="tm-ctrl-btn ${s.meetingDropdown === "more" ? "active" : ""}" id="tm-meet-more">${ICONS.dots()}<span>Více</span></button>
                        </div>

                        <button class="tm-btn-leave" id="tm-leave-call">${ICONS.phoneOff()} Odejít ⌄</button>
                    </div>

                    ${s.meetingDropdown === "react" ? `
                        <div class="tm-meeting-dropdown react-menu" data-stop-prop="1">
                            <div style="display:flex;justify-content:space-around;margin-bottom:10px;">
                                ${["👍", "❤️", "👏", "😂", "😮"].map((e) => `<button class="tm-react-emoji" style="font-size:22px;" data-meet-react="${e}">${e}</button>`).join("")}
                            </div>
                            <div class="tm-ctx-divider"></div>
                            <div class="tm-ctx-item" id="tm-ctrl-hand">
                                ${ICONS.hand()}
                                <span class="tm-ctx-item-label">${s.handRaised ? "Spustit ruku" : "Zvednout ruku"}</span>
                            </div>
                        </div>
                    ` : ""}

                    ${s.meetingDropdown === "controls" ? `
                        <div class="tm-meeting-dropdown controls-menu" data-stop-prop="1">
                            <h4 style="margin:0 0 8px;font-size:13.5px;">Ovládací prvky schůzky</h4>
                            <div class="tm-ctx-item" id="tm-toggle-lock">
                                <span class="tm-ctx-item-label">Zamknout schůzku</span>
                                <div class="tm-switch ${s.meetingLocked ? "on" : ""}"></div>
                            </div>
                            <div class="tm-ctx-item" id="tm-toggle-presenter">
                                <span class="tm-ctx-item-label">Prezentovat smí jen organizátor</span>
                                <div class="tm-switch ${s.presentersOrganizer ? "on" : ""}"></div>
                            </div>
                        </div>
                    ` : ""}

                    ${s.meetingDropdown === "more" ? `
                        <div class="tm-meeting-dropdown" data-stop-prop="1">
                            <div class="tm-more-grid">
                                <div class="tm-more-tile ${s.isRecording ? "active" : ""}" data-meet-action="record">${ICONS.record()}<span>Záznam</span></div>
                                <div class="tm-more-tile ${s.transcriptOn ? "active" : ""}" data-meet-action="transcribe">${ICONS.transcript()}<span>Přepsat</span></div>
                                <div class="tm-more-tile ${s.meetingTimerOn ? "active" : ""}" data-meet-action="timer">${ICONS.timer()}<span>Časovač</span></div>
                                <div class="tm-more-tile" data-meet-action="notes">${ICONS.notes()}<span>Poznámky</span></div>
                                <div class="tm-more-tile ${s.captionsOn ? "active" : ""}" data-meet-action="captions">${ICONS.captions()}<span>Titulky</span></div>
                                <div class="tm-more-tile ${s.breakoutPanelOpen ? "active" : ""}" data-meet-action="breakout">${ICONS.rooms()}<span>Místnosti</span></div>
                            </div>
                            <button class="tm-btn-dark" style="width:100%;justify-content:center;margin-bottom:8px;" data-meet-action="apps">Získat další aplikace a agenty</button>
                            <div class="tm-ctx-divider"></div>
                            <div class="tm-ctx-item" data-meet-action="view"><span class="tm-ctx-item-label">Zobrazení</span>${ICONS.chevRight()}</div>
                            <div class="tm-ctx-item" data-meet-action="conn"><span class="tm-ctx-item-label">Informace o připojení</span>${ICONS.chevRight()}</div>
                            <div class="tm-ctx-item" data-meet-action="settings"><span class="tm-ctx-item-label">Nastavení</span>${ICONS.chevRight()}</div>
                            <div class="tm-ctx-item" data-meet-action="report"><span class="tm-ctx-item-label">Nahlásit problém</span></div>
                            <div class="tm-ctx-item" data-meet-action="help"><span class="tm-ctx-item-label">Nápověda</span></div>
                        </div>
                    ` : ""}

                    ${s.meetingDropdown === "share" ? `
                        <div class="tm-meeting-dropdown share-menu" data-stop-prop="1">
                            <div class="tm-share-head">
                                <h4>Sdílet obsah</h4>
                                <div style="display:flex;align-items:center;gap:6px;font-size:11.5px;color:#c8c8d4;">
                                    <span>Zahrnout zvuk</span>
                                    <div class="tm-switch ${s.includeAudioShare ? "on" : ""}" id="tm-share-audio-toggle"></div>
                                </div>
                            </div>
                            <div class="tm-muted" style="font-size:11.5px;">Režim přednášejícího</div>
                            <div class="tm-presenter-row">
                                ${["content", "standout", "side", "reporter"].map((pm) => `<button class="tm-presenter-btn ${s.presenterMode === pm ? "active" : ""}" data-presenter-mode="${pm}" title="${pm}">${ICONS.panel()}</button>`).join("")}
                                <button class="tm-btn-dark" style="margin-left:auto;">Přidat pozadí</button>
                            </div>
                            <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-bottom:10px;">
                                <div class="tm-share-card" data-share-screen="desktop">
                                    <div class="tm-share-preview-box">${ICONS.openWin()}</div>
                                    <span>Obrazovka</span>
                                </div>
                                <div class="tm-share-card" data-share-screen="window">
                                    <div class="tm-share-preview-box">${ICONS.rooms()}</div>
                                    <span>Okno (6)</span>
                                </div>
                            </div>
                            <div class="tm-ppt-item" data-share-screen="whiteboard">
                                <span class="tm-app-icon" style="background:#0078d4;width:22px;height:22px;font-size:11px;">W</span>
                                <div><strong>Microsoft Whiteboard</strong><div class="tm-muted" style="font-size:10.5px;">Otevřít Whiteboard</div></div>
                            </div>
                            <div class="tm-ppt-item" data-share-screen="camera">
                                <span class="tm-app-icon" style="background:#3a3a44;width:22px;height:22px;font-size:11px;">${ICONS.video()}</span>
                                <div><strong>Obsah z kamery</strong><div class="tm-muted" style="font-size:10.5px;">Sdílejte dokument, tabuli a další</div></div>
                            </div>
                            <div class="tm-ctx-divider"></div>
                            <div style="font-weight:700;font-size:12px;margin:4px 0;">PowerPoint Live</div>
                            <div class="tm-muted" style="font-size:10.5px;margin-bottom:6px;">Během prezentace uvidíte poznámky, snímky a posluchače.</div>
                            ${[
                                "Audit_digi_prezentace_2026.pptx",
                                "Strategie_M365_Q4.pptx",
                                "Vysledky_auditu_Tym_digitalizace.pptx"
                            ].map((ppt) => `
                                <div class="tm-ppt-item" data-share-ppt="${escapeHtml(ppt)}">
                                    <span class="tm-ppt-badge">P</span>
                                    <span>${escapeHtml(ppt)}</span>
                                </div>
                            `).join("")}
                        </div>
                    ` : ""}

                    <div class="tm-meeting-body">
                        <div class="tm-meeting-video ${s.sharedPpt ? "ppt-mode" : ""}">
                            ${s.sharedPpt ? `
                                <div class="tm-ppt-stage">
                                    <div class="tm-ppt-slide">
                                        <div style="font-size:11px;color:#5b5fc7;font-weight:700;margin-bottom:8px;">POWERPOINT LIVE · ${escapeHtml(s.sharedPpt)}</div>
                                        <h2>${escapeHtml(SLIDES_DATA[s.slideIndex % SLIDES_DATA.length].title)}</h2>
                                        <p>${escapeHtml(SLIDES_DATA[s.slideIndex % SLIDES_DATA.length].body)}</p>
                                    </div>
                                    <div class="tm-ppt-controls">
                                        <div style="display:flex;align-items:center;gap:8px;">
                                            <button class="tm-btn-dark" id="tm-ppt-prev">◀ Předchozí</button>
                                            <span>Snímek ${(s.slideIndex % SLIDES_DATA.length) + 1} / ${SLIDES_DATA.length}</span>
                                            <button class="tm-btn-dark" id="tm-ppt-next">Další ▶</button>
                                        </div>
                                        <button class="tm-btn-danger" id="tm-ppt-stop">Ukončit prezentování</button>
                                    </div>
                                </div>
                            ` : `
                                ${ICONS.cameraPreview()}
                                <div class="tm-video-stage-badge">
                                    ${s.micOn ? ICONS.mic() : ICONS.micOff()}
                                    <span>${escapeHtml(s.meetingName)}${s.handRaised ? " · ✋ Ruka zvednuta" : ""}</span>
                                </div>
                                <div class="tm-video-participants-strip">
                                    ${s.participants.slice(1, 4).map((p) => `
                                        <div class="tm-tile-pip">
                                            <span class="tm-mini-avatar">${escapeHtml(getInitials(p))}</span>
                                            <span>${escapeHtml(p.split(" ")[0])}</span>
                                        </div>
                                    `).join("")}
                                    <div class="tm-tile-pip ${s.handRaised ? "hand-raised" : ""}">
                                        <span class="tm-mini-avatar" style="background:#5b5fc7;">JT</span>
                                        <span>Vy ${s.handRaised ? "✋" : ""}</span>
                                    </div>
                                </div>
                            `}
                            ${s.reactionBurst ? `<div class="tm-reaction-burst">${escapeHtml(s.reactionBurst)}</div>` : ""}
                            ${s.captionsOn ? `<div class="tm-captions-bar"><strong>Pavla Příkladová:</strong> Pojďme projít hlavní body a rozdělit se do místností.</div>` : ""}
                        </div>

                        ${s.breakoutPanelOpen ? `
                            <aside class="tm-meet-sidepanel">
                                <div class="tm-sp-head">
                                    <h4>Skupinové místnosti</h4>
                                    <button class="tm-icon-btn" data-close-sp="breakout">${ICONS.close()}</button>
                                </div>
                                <div class="tm-sp-body">
                                    <div class="tm-unassigned-box">
                                        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;">
                                            <strong style="font-size:12px;">Nepřiřazení účastníci (${unassigned.length})</strong>
                                            <button class="tm-link-btn" id="tm-breakout-assign-all">Přiřadit účastníky</button>
                                        </div>
                                        ${unassigned.length
                                            ? unassigned.map((p) => `<div style="font-size:12px;color:#d6d6e0;padding:2px 0;">• ${escapeHtml(p)}</div>`).join("")
                                            : `<div class="tm-muted" style="font-size:11.5px;">Všichni účastníci jsou přiřazeni.</div>`
                                        }
                                    </div>
                                    ${s.breakoutRooms.map((r, i) => `
                                        <div class="tm-room-card">
                                            <div class="tm-room-head">
                                                <span>${escapeHtml(r.name)} (${r.members.length})</span>
                                                <button class="tm-link-btn" data-breakout-assign="${i}">Přiřadit účastníky</button>
                                            </div>
                                            <div class="tm-room-members">
                                                ${r.members.length ? r.members.map((m) => `<span>• ${escapeHtml(m)}</span>`).join("") : `<span class="tm-muted">Zatím prázdná místnost</span>`}
                                            </div>
                                        </div>
                                    `).join("")}
                                    <button class="tm-btn-dark" id="tm-breakout-add" style="justify-content:center;">${ICONS.plus()} Přidat místnost</button>
                                </div>
                                <div class="tm-sp-foot">
                                    <button class="tm-btn-purple" id="tm-breakout-open" style="flex:1;justify-content:center;">
                                        ${s.breakoutRoomsOpen ? "Zavřít místnosti" : "Otevřít místnosti"}
                                    </button>
                                </div>
                            </aside>
                        ` : ""}

                        ${s.peoplePanelOpen ? `
                            <aside class="tm-meet-sidepanel">
                                <div class="tm-sp-head">
                                    <h4>Účastníci (${s.participants.length})</h4>
                                    <button class="tm-icon-btn" data-close-sp="people">${ICONS.close()}</button>
                                </div>
                                <div class="tm-sp-body">
                                    ${s.participants.map((p) => {
                                        const isMe = p.includes("Organizátor");
                                        const isMuted = s.mutedParticipants.includes(p);
                                        return `
                                            <div class="tm-member-row">
                                                <div style="display:flex;align-items:center;gap:8px;">
                                                    <span class="tm-mini-avatar">${escapeHtml(getInitials(p))}</span>
                                                    <span>${escapeHtml(p)}${isMe && s.handRaised ? " ✋" : ""}</span>
                                                </div>
                                                ${!isMe ? `<button class="tm-icon-btn" data-mute-participant="${escapeHtml(p)}" title="${isMuted ? "Ztlumeno" : "Ztlumit"}">${isMuted ? ICONS.micOff() : ICONS.mic()}</button>` : ""}
                                            </div>
                                        `;
                                    }).join("")}
                                </div>
                            </aside>
                        ` : ""}

                        ${s.meetingChatOpen ? `
                            <aside class="tm-meet-sidepanel">
                                <div class="tm-sp-head">
                                    <h4>Chat schůzky</h4>
                                    <button class="tm-icon-btn" data-close-sp="chat">${ICONS.close()}</button>
                                </div>
                                <div class="tm-sp-body">
                                    ${s.meetingChatMessages.map((m) => `
                                        <div style="background:#29292f;padding:8px 10px;border-radius:6px;font-size:12.5px;">
                                            <div style="font-size:11px;color:#9ba0ad;margin-bottom:2px;"><strong>${escapeHtml(m.author)}</strong> · ${escapeHtml(m.time)}</div>
                                            <div>${formatMessageText(m.text)}</div>
                                        </div>
                                    `).join("")}
                                </div>
                                <div class="tm-sp-foot">
                                    <input type="text" id="tm-meet-chat-inp" value="${escapeHtml(s.meetingChatDraft)}" placeholder="Napište zprávu..." style="flex:1;background:#18181c;border:1px solid #3d3d46;border-radius:4px;color:#fff;padding:6px 8px;font-size:12.5px;outline:none;">
                                    <button class="tm-btn-purple" id="tm-meet-chat-send">${ICONS.send()}</button>
                                </div>
                            </aside>
                        ` : ""}
                    </div>
                </div>
            `;
        },

        bindEvents() {
            const c = this.container;
            const s = this.state;

            c.querySelectorAll("[data-stop-prop]").forEach((el) => {
                el.addEventListener("click", (e) => e.stopPropagation());
            });

            c.querySelector("#tm-root")?.addEventListener("click", () => {
                let changed = false;
                if (s.contextMenu.open || s.appsFlyoutOpen || s.presenceOpen || s.settingsOpen || s.attachOpen || s.searchDropdownOpen || s.meetingDropdown) {
                    s.contextMenu.open = false;
                    s.contextMenu.submenu = null;
                    s.appsFlyoutOpen = false;
                    s.presenceOpen = false;
                    s.settingsOpen = false;
                    s.attachOpen = false;
                    s.searchDropdownOpen = false;
                    s.meetingDropdown = null;
                    changed = true;
                }
                if (s.activeRail === "onedrive" && window.SandboxModules.onedrive?.state) {
                    const os = window.SandboxModules.onedrive.state;
                    if (os.contextMenu?.open || os.createMenuOpen) {
                        os.contextMenu.open = false;
                        os.createMenuOpen = false;
                        changed = true;
                    }
                }
                if (changed) this.render();
            });

            // Návrat na plochu Windows 11
            c.querySelector("#tm-back-to-win11")?.addEventListener("click", (e) => {
                e.stopPropagation();
                if (window.SandboxModules.onedrive) {
                    window.SandboxModules.onedrive.state.environment = "desktop";
                    window.SandboxModules.onedrive.render();
                }
            });

            // Titlebar controls
            c.querySelector("#tm-toggle-pane")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.paneCollapsed = !s.paneCollapsed;
                this.render();
            });
            c.querySelector("#tm-nav-back")?.addEventListener("click", (e) => {
                e.stopPropagation();
                if (s.navIndex > 0) {
                    s.navIndex--;
                    const h = s.navHistory[s.navIndex];
                    s.activeRail = h.rail;
                    s.selectedItemType = h.type;
                    s.selectedItemId = h.id;
                    this.render();
                }
            });
            c.querySelector("#tm-nav-fwd")?.addEventListener("click", (e) => {
                e.stopPropagation();
                if (s.navIndex < s.navHistory.length - 1) {
                    s.navIndex++;
                    const h = s.navHistory[s.navIndex];
                    s.activeRail = h.rail;
                    s.selectedItemType = h.type;
                    s.selectedItemId = h.id;
                    this.render();
                }
            });
            c.querySelector("#tm-tb-settings")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.settingsOpen = !s.settingsOpen;
                s.presenceOpen = false;
                this.render();
            });
            c.querySelectorAll("[data-settings-action]").forEach((el) => {
                el.addEventListener("click", () => {
                    const a = el.getAttribute("data-settings-action");
                    s.settingsOpen = false;
                    if (a === "notif") {
                        s.notifModal = { open: true, targetType: "team", targetId: "team_projekty", targetName: "Obecná oznámení", mode: "all" };
                    } else if (a === "shortcuts") {
                        this.callbacks.onInfo("Ctrl+E / Ctrl+G: Hledání | Enter: Odeslat zprávu | Esc: Zavřít nabídku.");
                    } else if (a === "theme") {
                        this.callbacks.onInfo("Aktivní vzhled: Tmavý (Teams 2.1).");
                    }
                    this.render();
                });
            });
            c.querySelector("#tm-user-avatar-btn")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.presenceOpen = !s.presenceOpen;
                s.settingsOpen = false;
                this.render();
            });
            c.querySelectorAll("[data-set-presence]").forEach((el) => {
                el.addEventListener("click", () => {
                    s.presence = el.getAttribute("data-set-presence");
                    s.presenceOpen = false;
                    this.render();
                    this.callbacks.onInfo("Stav byl změněn.");
                });
            });

            // Globální vyhledávání (#tm-top-search)
            const topSearch = c.querySelector("#tm-top-search");
            topSearch?.addEventListener("focus", () => {
                if (s.activeRail !== "onedrive" && s.searchQuery.trim() && !s.searchDropdownOpen) {
                    s.searchDropdownOpen = true;
                    this.preserveFocusRender("#tm-top-search");
                }
            });
            topSearch?.addEventListener("input", (e) => {
                s.searchQuery = e.target.value;
                if (s.activeRail !== "onedrive") {
                    s.searchDropdownOpen = true;
                    this.preserveFocusRender("#tm-top-search");
                }
            });
            topSearch?.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    const q = e.target.value.trim();
                    s.searchQuery = e.target.value;
                    if (s.activeRail === "onedrive" && window.SandboxModules.onedrive) {
                        window.SandboxModules.onedrive.state.searchQuery = q;
                        this.preserveFocusRender("#tm-top-search");
                        if (q) this.callbacks.onAction({ action: "onedrive_search", completed: true });
                    } else {
                        s.searchDropdownOpen = true;
                        this.preserveFocusRender("#tm-top-search");
                        if (q) this.callbacks.onAction({ action: "search_teams", query: q });
                    }
                }
            });
            c.querySelector("#tm-search-clear")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.searchQuery = "";
                s.searchDropdownOpen = false;
                if (s.activeRail === "onedrive" && window.SandboxModules.onedrive) {
                    window.SandboxModules.onedrive.state.searchQuery = "";
                }
                this.render();
            });
            c.querySelectorAll("#tm-focus-search, #tm-focus-search2").forEach((b) => {
                b.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const inp = this.container.querySelector("#tm-top-search");
                    if (inp) { inp.focus(); inp.select(); }
                });
            });
            c.querySelectorAll("[data-jump-type]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const type = el.getAttribute("data-jump-type");
                    const id = el.getAttribute("data-jump-id");
                    s.activeRail = "chat";
                    s.selectedItemType = type;
                    s.selectedItemId = id;
                    s.convTab = "chat";
                    s.searchDropdownOpen = false;
                    this.pushNav("chat", type, id);
                    this.render();
                });
            });
            c.querySelectorAll("[data-jump-file]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.searchDropdownOpen = false;
                    s.activeRail = "chat";
                    s.convTab = "shared";
                    this.render();
                });
            });

            // Rail
            c.querySelectorAll("[data-rail]").forEach((btn) => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const r = btn.getAttribute("data-rail");
                    s.activeRail = r;
                    s.appsFlyoutOpen = false;
                    s.searchDropdownOpen = false;
                    this.pushNav(r, s.selectedItemType, s.selectedItemId);
                    this.render();
                });
            });
            c.querySelector("#tm-btn-apps-flyout")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.appsFlyoutOpen = !(s.appsFlyoutOpen && s.appsFlyoutMode === "more");
                s.appsFlyoutMode = "more";
                this.render();
            });
            c.querySelector("#tm-btn-apps-plus")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.appsFlyoutOpen = !(s.appsFlyoutOpen && s.appsFlyoutMode === "apps");
                s.appsFlyoutMode = "apps";
                this.render();
            });
            c.querySelector("#tm-apps-search-inp")?.addEventListener("input", (e) => {
                s.appSearchQuery = e.target.value;
                this.preserveFocusRender("#tm-apps-search-inp");
            });
            c.querySelectorAll("[data-pin-app]").forEach((btn) => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const id = btn.getAttribute("data-pin-app");
                    if (s.pinnedApps.includes(id)) {
                        s.pinnedApps = s.pinnedApps.filter((x) => x !== id);
                    } else {
                        s.pinnedApps.push(id);
                    }
                    this.render();
                });
            });
            c.querySelectorAll("[data-launch-app]").forEach((row) => {
                row.addEventListener("click", (e) => {
                    if (e.target.closest("[data-pin-app]")) return;
                    const appId = row.getAttribute("data-launch-app");
                    s.appsFlyoutOpen = false;
                    if (appId === "onedrive") {
                        s.activeRail = "onedrive";
                        this.render();
                        this.callbacks.onInfo("OneDrive byl otevřen přímo v záložce Microsoft Teams.");
                        return;
                    }
                    this.render();
                    this.callbacks.onAction({ action: "open_teams_app", appId });
                    this.callbacks.onInfo("Otevřeli jste aplikaci '" + appId + "' v prostředí Teams.");
                });
            });

            // Filtry & navigace v levém panelu
            c.querySelectorAll("[data-filter]").forEach((pill) => {
                pill.addEventListener("click", () => {
                    s.chatFilter = pill.getAttribute("data-filter");
                    this.render();
                });
            });
            c.querySelectorAll("[data-act-filter]").forEach((pill) => {
                pill.addEventListener("click", () => {
                    const f = pill.getAttribute("data-act-filter");
                    s.activityFilter = s.activityFilter === f ? "all" : f;
                    this.render();
                });
            });
            c.querySelectorAll("[data-act-click]").forEach((card) => {
                card.addEventListener("click", () => {
                    const id = card.getAttribute("data-act-click");
                    s.selectedActivityId = id;
                    const act = s.activities.find((x) => x.id === id);
                    if (act) act.unread = false;
                    this.render();
                });
            });
            c.querySelector("#tm-act-reply-send")?.addEventListener("click", () => {
                const inp = this.container.querySelector("#tm-act-reply-inp");
                const txt = inp?.value.trim();
                if (!txt) return;
                this.callbacks.onInfo("Odpověď byla odeslána do vlákna.");
                inp.value = "";
                this.callbacks.onAction({ action: "thread_reply", text: txt });
            });
            c.querySelector("#tm-act-reply-inp")?.addEventListener("keydown", (e) => {
                if (e.key === "Enter") c.querySelector("#tm-act-reply-send")?.click();
            });

            c.querySelectorAll("[data-toggle-section]").forEach((el) => {
                el.addEventListener("click", () => {
                    const id = el.getAttribute("data-toggle-section");
                    s.collapsedSections[id] = !s.collapsedSections[id];
                    this.render();
                });
            });
            c.querySelectorAll("[data-toggle-team]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target.closest(".tm-hover-icon-btn")) return;
                    const id = el.getAttribute("data-toggle-team");
                    s.collapsedTeams[id] = !s.collapsedTeams[id];
                    this.render();
                });
            });
            c.querySelectorAll("[data-select-chat]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target.closest(".tm-hover-icon-btn")) return;
                    const id = el.getAttribute("data-select-chat");
                    s.selectedItemType = "chat";
                    s.selectedItemId = id;
                    s.convTab = "chat";
                    s.replyQuote = null;
                    s.activeInlineReplyKey = null;
                    const ch = s.chats.find((x) => x.id === id);
                    if (ch) ch.unread = false;
                    this.pushNav("chat", "chat", id);
                    this.render();
                });
            });
            c.querySelectorAll("[data-select-channel]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target.closest(".tm-hover-icon-btn")) return;
                    const id = el.getAttribute("data-select-channel");
                    s.selectedItemType = "channel";
                    s.selectedItemId = id;
                    s.convTab = "chat";
                    s.channelComposerOpen = false;
                    s.replyQuote = null;
                    s.activeInlineReplyKey = null;
                    const info = this.findChannel(id);
                    if (info) info.channel.unread = false;
                    this.pushNav("chat", "channel", id);
                    this.render();
                });
            });
            c.querySelector("#tm-quick-copilot")?.addEventListener("click", () => {
                this.callbacks.onInfo("Copilot shrnuje vaše konverzace a úkoly.");
            });
            c.querySelector("[data-quick='saved']")?.addEventListener("click", () => {
                s.convTab = "saved";
                this.render();
            });
            c.querySelectorAll("[data-tab]").forEach((el) => {
                el.addEventListener("click", () => {
                    s.convTab = el.getAttribute("data-tab");
                    this.render();
                });
            });
            c.querySelectorAll("[data-unsave]").forEach((el) => {
                el.addEventListener("click", () => {
                    s.savedMessages.splice(Number(el.getAttribute("data-unsave")), 1);
                    this.render();
                });
            });
            c.querySelector("#tm-conv-members-btn")?.addEventListener("click", () => {
                s.membersTeamId = s.teamsList[0]?.id || "team_projekty";
                this.render();
                this.callbacks.onAction({ action: "manage_members", teamId: s.membersTeamId });
            });

            // New chat modal
            c.querySelector("#tm-new-chat-btn")?.addEventListener("click", () => { s.newChatModalOpen = true; this.render(); });
            c.querySelectorAll("#tm-newchat-close, #tm-newchat-cancel, #tm-newchat-backdrop").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target === el) { s.newChatModalOpen = false; this.render(); }
                });
            });
            c.querySelector("#tm-newchat-create")?.addEventListener("click", () => {
                const name = c.querySelector("#tm-newchat-name")?.value.trim();
                if (!name) return;
                const newId = "chat_custom_" + Date.now();
                s.chats.unshift({ id: newId, name, initials: getInitials(name), status: "available", unread: false, muted: false, notifMode: "all", section: "chats", messages: [] });
                s.newChatModalOpen = false;
                s.selectedItemType = "chat";
                s.selectedItemId = newId;
                s.convTab = "chat";
                this.render();
            });

            // Kontextové menu (right-click & •••)
            c.querySelectorAll("[data-ctx-id]").forEach((item) => {
                item.addEventListener("contextmenu", (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    this.openContextMenu(e.clientX, e.clientY, item.getAttribute("data-ctx-type"), item.getAttribute("data-ctx-id"));
                });
            });
            c.querySelectorAll("[data-dots-id]").forEach((btn) => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const rect = btn.getBoundingClientRect();
                    this.openContextMenu(rect.left - 190, rect.bottom + 4, btn.getAttribute("data-dots-type"), btn.getAttribute("data-dots-id"));
                });
            });
            c.querySelectorAll("[data-open-notif-id]").forEach((btn) => {
                btn.addEventListener("click", (e) => {
                    e.stopPropagation();
                    this.openNotifModal(btn.getAttribute("data-open-notif-type"), btn.getAttribute("data-open-notif-id"));
                });
            });
            c.querySelectorAll("[data-ctx-action]").forEach((actEl) => {
                actEl.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const actionName = actEl.getAttribute("data-ctx-action");
                    if (actionName === "move_section") {
                        s.contextMenu.submenu = "sections";
                        this.render();
                        return;
                    }
                    const { targetType, targetId } = s.contextMenu;
                    s.contextMenu.open = false;
                    s.contextMenu.submenu = null;
                    this.handleContextMenuAction(actionName, targetType, targetId);
                });
            });
            c.querySelectorAll("[data-move-to-section]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const targetSec = el.getAttribute("data-move-to-section");
                    const { targetId } = s.contextMenu;
                    s.contextMenu.open = false;
                    s.contextMenu.submenu = null;
                    const chat = s.chats.find((x) => x.id === targetId);
                    if (chat) {
                        if (targetSec === "new") {
                            const newSecId = "sec_" + Date.now();
                            s.customSections.push({ id: newSecId, label: "Vlastní oddíl " + (s.customSections.length + 1) });
                            chat.section = newSecId;
                        } else {
                            chat.section = targetSec;
                        }
                        this.render();
                        this.callbacks.onAction({ action: "organize_section", targetId });
                        this.callbacks.onInfo("Položka byla přesunuta do oddílu.");
                    } else {
                        this.render();
                    }
                });
            });

            // Notification Settings modal
            c.querySelectorAll("[data-notif-mode]").forEach((el) => {
                el.addEventListener("click", () => {
                    s.notifModal.mode = el.getAttribute("data-notif-mode");
                    this.render();
                });
            });
            c.querySelectorAll("#tm-notif-close, #tm-notif-cancel, #tm-notif-backdrop").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target === el) { s.notifModal.open = false; this.render(); }
                });
            });
            c.querySelector("#tm-notif-save")?.addEventListener("click", () => {
                const { targetType, targetId, mode, targetName } = s.notifModal;
                if (targetType === "team") {
                    const tm = s.teamsList.find((x) => x.id === targetId);
                    if (tm) tm.notifMode = mode;
                } else if (targetType === "channel") {
                    const info = this.findChannel(targetId);
                    if (info) { info.channel.notifMode = mode; info.channel.muted = (mode === "off"); }
                } else if (targetType === "chat") {
                    const ch = s.chats.find((x) => x.id === targetId);
                    if (ch) { ch.notifMode = mode; ch.muted = (mode === "off"); }
                }
                s.notifModal.open = false;
                this.render();
                this.callbacks.onInfo("Nastavení oznámení pro '" + targetName + "' bylo uloženo.");
                this.callbacks.onAction({ action: "notif_settings", targetId, mode });
            });

            // Reactions, reply quote, inline reply, edit, pin
            c.querySelectorAll("[data-react]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const key = el.getAttribute("data-react");
                    const emoji = el.getAttribute("data-emoji");
                    const found = this.findMessage(key);
                    if (found) {
                        found.obj.reactions = normalizeReactions(found.obj.reactions);
                        const existing = found.obj.reactions.find((r) => r.emoji === emoji);
                        if (existing) existing.count++;
                        else found.obj.reactions.push({ emoji, count: 1 });
                    }
                    this.render();
                    this.callbacks.onAction({ action: "react_message", targetId: key, emoji });
                });
            });
            c.querySelectorAll("[data-reply]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    const key = el.getAttribute("data-reply");
                    const found = this.findMessage(key);
                    if (!found) return;
                    if (found.type === "channel") {
                        s.activeInlineReplyKey = key;
                        s.inlineReplyDraft = "";
                        this.render();
                        this.container.querySelector("#tm-inline-reply-inp")?.focus();
                    } else {
                        s.replyQuote = { key, author: found.obj.author, text: found.obj.text };
                        this.render();
                        this.container.querySelector("#tm-msg-input")?.focus();
                    }
                });
            });
            c.querySelector("#tm-cancel-quote")?.addEventListener("click", () => {
                s.replyQuote = null;
                this.render();
            });
            c.querySelector("#tm-inline-reply-inp")?.addEventListener("input", (e) => {
                s.inlineReplyDraft = e.target.value;
            });
            const submitInlineReply = () => {
                const key = s.activeInlineReplyKey;
                const txt = (this.container.querySelector("#tm-inline-reply-inp")?.value || "").trim();
                if (!key || !txt) return;
                s.threads[key] = s.threads[key] || [];
                s.threads[key].push({ author: "Já", time: "Právě teď", text: txt });
                s.activeInlineReplyKey = null;
                s.inlineReplyDraft = "";
                this.render();
                this.callbacks.onAction({ action: "thread_reply", targetId: key, text: txt });
            };
            c.querySelector("#tm-inline-reply-send")?.addEventListener("click", submitInlineReply);
            c.querySelector("#tm-inline-reply-inp")?.addEventListener("keydown", (e) => {
                if (e.key === "Enter") submitInlineReply();
            });
            c.querySelector("#tm-inline-reply-cancel")?.addEventListener("click", () => {
                s.activeInlineReplyKey = null;
                s.inlineReplyDraft = "";
                this.render();
            });

            c.querySelectorAll("[data-edit-open]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.editKey = el.getAttribute("data-edit-open");
                    this.render();
                    this.container.querySelector("#tm-edit-inp")?.focus();
                });
            });
            c.querySelector("[data-edit-save]")?.addEventListener("click", (e) => {
                const key = e.currentTarget.getAttribute("data-edit-save");
                const val = this.container.querySelector("#tm-edit-inp")?.value.trim();
                const found = this.findMessage(key);
                if (found && val) {
                    found.obj.text = val;
                    found.obj.edited = true;
                    s.editKey = null;
                    this.render();
                    this.callbacks.onAction({ action: "edit_message", targetId: key });
                }
            });
            c.querySelector("[data-edit-cancel]")?.addEventListener("click", () => {
                s.editKey = null;
                this.render();
            });
            c.querySelector("#tm-edit-inp")?.addEventListener("keydown", (e) => {
                if (e.key === "Enter") c.querySelector("[data-edit-save]")?.click();
            });
            c.querySelectorAll("[data-pin-msg]").forEach((el) => {
                el.addEventListener("click", (e) => {
                    e.stopPropagation();
                    this.pinMessage(el.getAttribute("data-pin-msg"));
                });
            });

            // Channel video card
            c.querySelector("#tm-play-video")?.addEventListener("click", () => {
                this.callbacks.onAction({ action: "play_recording", status: "started" });
                this.callbacks.onInfo("Přehrávání záznamu schůzky bylo spuštěno.");
            });

            // Composer & formatting toolbar
            c.querySelector("#tm-open-channel-composer")?.addEventListener("click", () => {
                s.channelComposerOpen = true;
                s.composerExpanded = true;
                this.render();
                this.container.querySelector("#tm-composer-subject")?.focus();
            });
            c.querySelector("#tm-composer-subject")?.addEventListener("input", (e) => {
                s.composerSubject = e.target.value;
            });
            c.querySelector("#tm-msg-input")?.addEventListener("input", (e) => {
                s.composerDraft = e.target.value;
            });
            c.querySelector("#tm-toggle-format")?.addEventListener("click", () => {
                s.composerExpanded = !s.composerExpanded;
                this.render();
                if (s.composerExpanded) this.callbacks.onAction({ action: "expand_formatter", value: true });
            });
            c.querySelector("#tm-close-format")?.addEventListener("click", () => {
                s.composerExpanded = false;
                s.channelComposerOpen = false;
                s.composerDraft = "";
                s.composerSubject = "";
                this.render();
            });
            c.querySelectorAll("[data-fmt]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    const fmt = btn.getAttribute("data-fmt");
                    const ta = this.container.querySelector("#tm-msg-input");
                    if (!ta) return;
                    const start = ta.selectionStart || 0;
                    const end = ta.selectionEnd || 0;
                    const val = ta.value;
                    const sel = val.slice(start, end) || "text";
                    let insert = sel;
                    if (fmt === "bold") insert = "**" + sel + "**";
                    else if (fmt === "italic") insert = "*" + sel + "*";
                    else if (fmt === "underline") insert = "__" + sel + "__";
                    else if (fmt === "strike") insert = "~~" + sel + "~~";
                    else if (fmt === "code") insert = "`" + sel + "`";
                    else if (fmt === "quote") insert = "> " + sel;
                    else if (fmt === "ul") insert = "• " + sel;
                    else if (fmt === "ol") insert = "1. " + sel;
                    else if (fmt === "link") insert = sel + " (https://)";
                    s.composerDraft = val.slice(0, start) + insert + val.slice(end);
                    this.render();
                    this.container.querySelector("#tm-msg-input")?.focus();
                });
            });
            c.querySelector("#tm-emoji-insert")?.addEventListener("click", () => {
                s.composerDraft = (s.composerDraft || "") + " 👍";
                this.render();
                this.container.querySelector("#tm-msg-input")?.focus();
            });
            c.querySelector("#tm-loop-insert")?.addEventListener("click", () => {
                this.callbacks.onInfo("Komponenta Loop byla připravena k vložení.");
            });
            c.querySelector("#tm-attach")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.attachOpen = !s.attachOpen;
                this.render();
            });
            c.querySelector("[data-attach-local]")?.addEventListener("click", () => {
                s.attachOpen = false;
                this.render();
                this.callbacks.onInfo("Vyberte prosím cloudový soubor z OneDrive (doporučený postup).");
            });
            c.querySelectorAll("[data-attach-file]").forEach((el) => {
                el.addEventListener("click", () => {
                    const fId = el.getAttribute("data-attach-file");
                    const f = s.files.find((x) => x.id === fId) || s.files[0];
                    s.attachOpen = false;
                    if (s.selectedItemType === "chat") {
                        const ch = s.chats.find((x) => x.id === s.selectedItemId);
                        if (ch) ch.messages.push({ author: "Já", time: "Právě teď", text: "Posílám soubor ke kontrole:", mine: true, seen: false, file: f, reactions: [] });
                    }
                    s.convTab = "chat";
                    this.render();
                    this.callbacks.onInfo("Soubor '" + f.name + "' byl sdílen z OneDrive.");
                    this.callbacks.onAction({ action: "share_file", source: "onedrive", fileName: f.name });
                });
            });
            c.querySelector("#tm-share-file")?.addEventListener("click", () => {
                this.callbacks.onInfo("Soubor z OneDrive byl sdílen v konverzaci.");
                this.callbacks.onAction({ action: "share_file", source: "onedrive" });
            });
            c.querySelector("#tm-send-msg")?.addEventListener("click", () => this.sendMessage());
            c.querySelector("#tm-msg-input")?.addEventListener("keydown", (e) => {
                if (e.key === "Enter" && !e.shiftKey) {
                    e.preventDefault();
                    this.sendMessage();
                }
            });

            // Kalendář
            c.querySelectorAll("[data-toggle-cal]").forEach((row) => {
                row.addEventListener("click", () => {
                    const key = row.getAttribute("data-toggle-cal");
                    s.activeCalendars[key] = !s.activeCalendars[key];
                    this.render();
                });
            });
            c.querySelector("#tm-cal-today")?.addEventListener("click", () => {
                this.callbacks.onInfo("Zobrazen aktuální týden (12. – 18. říjen 2026).");
            });
            c.querySelector("#tm-cal-new-event")?.addEventListener("click", () => {
                s.newEventModalOpen = true;
                s.eventTab = "details";
                this.render();
            });
            c.querySelectorAll("[data-cal-slot]").forEach((slot) => {
                slot.addEventListener("click", (e) => {
                    if (e.target.closest("[data-ev-id]")) return;
                    s.eventDayLabel = slot.getAttribute("data-cal-slot");
                    s.newEventModalOpen = true;
                    s.eventTab = "details";
                    this.render();
                });
            });
            c.querySelectorAll("[data-ev-id]").forEach((evEl) => {
                evEl.addEventListener("click", (e) => {
                    e.stopPropagation();
                    s.eventDetailId = evEl.getAttribute("data-ev-id");
                    this.render();
                });
            });
            c.querySelectorAll("#tm-evdetail-close, #tm-evdetail-close2, #tm-evdetail-backdrop").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target === el) { s.eventDetailId = null; this.render(); }
                });
            });
            c.querySelector("#tm-evdetail-join")?.addEventListener("click", () => {
                const ev = s.events.find((x) => x.id === s.eventDetailId);
                if (ev) s.meetingName = ev.title;
                s.eventDetailId = null;
                s.meetingPhase = "lobby";
                this.render();
            });
            c.querySelectorAll("#tm-close-event, #tm-event-backdrop").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target === el) { s.newEventModalOpen = false; this.render(); }
                });
            });
            c.querySelector("#tm-ev-title")?.addEventListener("input", (e) => {
                s.eventTitle = e.target.value;
            });
            c.querySelector("#tm-ev-teams-toggle")?.addEventListener("click", () => {
                s.eventTeamsToggle = !s.eventTeamsToggle;
                this.render();
            });
            c.querySelectorAll("[data-ev-tab]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    s.eventTab = btn.getAttribute("data-ev-tab");
                    this.render();
                });
            });
            c.querySelector("#tm-poll-add")?.addEventListener("click", () => {
                s.pollOptions.push({ label: "Pá 23.10.2026 09:00 - 09:30 (30 min)", votes: "0" });
                this.render();
            });
            c.querySelectorAll("[data-pick-slot]").forEach((cell) => {
                cell.addEventListener("click", () => {
                    s.selectedFreeSlot = cell.getAttribute("data-pick-slot");
                    this.render();
                });
            });
            c.querySelector("#tm-save-event")?.addEventListener("click", () => {
                if (s.selectedFreeSlot === "11:00") {
                    s.events.push({ id: "ev_" + Date.now(), dayIdx: 2, hour: "11:00", title: s.eventTitle || "Nová schůzka", cal: "personal", duration: 1, desc: "Naplánováno přes Plánovač dostupnosti." });
                    s.newEventModalOpen = false;
                    this.render();
                    this.callbacks.onInfo("Schůzka byla uložena do kalendáře na 11:00 – 11:30.");
                    this.callbacks.onAction({ action: "schedule_meeting_free_slot", slot: "11:00" });
                } else if (this.mission?.id === "m_teams_2") {
                    this.callbacks.onMistake("Než schůzku uložíš, přepni na 'Plánovač' a vyber volný čas (11:00 – 11:30), kdy mají všichni účastníci čas!");
                } else {
                    s.newEventModalOpen = false;
                    this.render();
                    this.callbacks.onInfo("Událost byla uložena. Tip: v Plánovači můžete ověřit dostupnost kolegů.");
                }
            });

            // Members modal (m_teams_13)
            c.querySelectorAll("#tm-members-backdrop, [data-close-overlay='members']").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target === el || el.hasAttribute("data-close-overlay")) {
                        s.membersTeamId = null;
                        this.render();
                    }
                });
            });
            c.querySelectorAll("[data-member-role]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    const idx = Number(btn.getAttribute("data-member-role"));
                    const list = s.teamMembers[s.membersTeamId] || [];
                    const member = list[idx];
                    if (member) {
                        member.role = member.role === "vlastník" ? "člen" : "vlastník";
                        this.render();
                        this.callbacks.onInfo("Role uživatele '" + member.name + "' byla změněna na " + member.role + ".");
                        this.callbacks.onAction({ action: "manage_members", teamId: s.membersTeamId, change: "role" });
                    }
                });
            });

            // Okamžitá schůzka & Lobby
            c.querySelectorAll("#tm-btn-meet-now, #tm-cal-meet-now").forEach((b) => {
                b.addEventListener("click", () => { s.meetNowPopupOpen = true; this.render(); });
            });
            c.querySelectorAll("#tm-close-meetnow, #tm-meetnow-backdrop").forEach((el) => {
                el.addEventListener("click", (e) => {
                    if (e.target === el) { s.meetNowPopupOpen = false; this.render(); }
                });
            });
            c.querySelector("#tm-meetnow-title")?.addEventListener("input", (e) => {
                s.meetingName = e.target.value;
            });
            c.querySelector("#tm-copy-meet-link")?.addEventListener("click", () => {
                this.callbacks.onInfo("Odkaz ke sdílení schůzky byl zkopírován do schránky.");
            });
            c.querySelector("#tm-go-lobby")?.addEventListener("click", () => {
                s.meetNowPopupOpen = false;
                s.meetingPhase = "lobby";
                this.render();
            });
            c.querySelector("#tm-lobby-title")?.addEventListener("input", (e) => {
                s.meetingName = e.target.value;
            });
            c.querySelector("#tm-lobby-cam-toggle")?.addEventListener("click", () => {
                s.camOn = !s.camOn;
                this.render();
            });
            c.querySelector("#tm-lobby-mic-toggle")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.micOn = !s.micOn;
                this.render();
            });
            c.querySelectorAll("[data-audio-mode]").forEach((card) => {
                card.addEventListener("click", (e) => {
                    if (e.target.closest("#tm-lobby-mic-toggle")) return;
                    s.lobbyAudioMode = card.getAttribute("data-audio-mode");
                    this.render();
                });
            });
            c.querySelector("#tm-join-active-call")?.addEventListener("click", () => {
                s.meetingPhase = "active";
                s.meetingElapsedSec = 0;
                this.startMeetingTimer();
                this.render();
            });
            c.querySelectorAll("#tm-leave-call, #tm-leave-call2").forEach((b) => {
                b.addEventListener("click", () => {
                    this.stopMeetingTimer();
                    s.meetingPhase = null;
                    s.meetingDropdown = null;
                    s.breakoutPanelOpen = false;
                    s.peoplePanelOpen = false;
                    s.meetingChatOpen = false;
                    s.sharedPpt = null;
                    this.render();
                });
            });

            // Active meeting controls
            c.querySelector("#tm-ctrl-mic")?.addEventListener("click", () => {
                s.micOn = !s.micOn;
                this.render();
                this.callbacks.onAction({ action: "toggle_mic", value: s.micOn });
            });
            c.querySelector("#tm-ctrl-cam")?.addEventListener("click", () => {
                s.camOn = !s.camOn;
                this.render();
                this.callbacks.onAction({ action: "toggle_camera", value: s.camOn });
            });
            c.querySelector("#tm-meet-share")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.meetingDropdown = s.meetingDropdown === "share" ? null : "share";
                this.render();
            });
            c.querySelector("#tm-meet-more")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.meetingDropdown = s.meetingDropdown === "more" ? null : "more";
                this.render();
            });
            c.querySelector("#tm-ctrl-react")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.meetingDropdown = s.meetingDropdown === "react" ? null : "react";
                this.render();
            });
            c.querySelector("#tm-ctrl-controls")?.addEventListener("click", (e) => {
                e.stopPropagation();
                s.meetingDropdown = s.meetingDropdown === "controls" ? null : "controls";
                this.render();
            });
            c.querySelector("#tm-ctrl-hand")?.addEventListener("click", () => {
                s.handRaised = !s.handRaised;
                s.meetingDropdown = null;
                this.render();
                this.callbacks.onAction({ action: "raise_hand", value: s.handRaised });
            });
            c.querySelectorAll("[data-meet-react]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    const em = btn.getAttribute("data-meet-react");
                    s.reactionBurst = em;
                    s.meetingDropdown = null;
                    this.render();
                    if (this._burstTimer) clearTimeout(this._burstTimer);
                    this._burstTimer = setTimeout(() => {
                        if (this.state) { this.state.reactionBurst = null; }
                        this.container?.querySelector(".tm-reaction-burst")?.remove();
                    }, 2200);
                    this.callbacks.onAction({ action: "meeting_reaction", reaction: em });
                });
            });
            c.querySelector("#tm-toggle-lock")?.addEventListener("click", () => {
                s.meetingLocked = !s.meetingLocked;
                this.render();
            });
            c.querySelector("#tm-toggle-presenter")?.addEventListener("click", () => {
                s.presentersOrganizer = !s.presentersOrganizer;
                this.render();
            });
            c.querySelector("#tm-ctrl-people")?.addEventListener("click", () => {
                s.peoplePanelOpen = !s.peoplePanelOpen;
                if (s.peoplePanelOpen) { s.breakoutPanelOpen = false; s.meetingChatOpen = false; }
                this.render();
                if (s.peoplePanelOpen) this.callbacks.onAction({ action: "meeting_feature", feature: "people" });
            });
            c.querySelector("#tm-ctrl-chat")?.addEventListener("click", () => {
                s.meetingChatOpen = !s.meetingChatOpen;
                if (s.meetingChatOpen) { s.breakoutPanelOpen = false; s.peoplePanelOpen = false; }
                this.render();
                if (s.meetingChatOpen) this.callbacks.onAction({ action: "meeting_chat_open" });
            });
            c.querySelectorAll("[data-close-sp]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    const which = btn.getAttribute("data-close-sp");
                    if (which === "breakout") s.breakoutPanelOpen = false;
                    if (which === "people") s.peoplePanelOpen = false;
                    if (which === "chat") s.meetingChatOpen = false;
                    this.render();
                });
            });
            c.querySelectorAll("[data-mute-participant]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    const p = btn.getAttribute("data-mute-participant");
                    if (s.mutedParticipants.includes(p)) s.mutedParticipants = s.mutedParticipants.filter((x) => x !== p);
                    else s.mutedParticipants.push(p);
                    this.render();
                });
            });
            c.querySelector("#tm-meet-chat-inp")?.addEventListener("input", (e) => { s.meetingChatDraft = e.target.value; });
            const sendMeetChat = () => {
                const txt = (this.container.querySelector("#tm-meet-chat-inp")?.value || "").trim();
                if (!txt) return;
                s.meetingChatMessages.push({ author: "Já", time: "Právě teď", text: txt });
                s.meetingChatDraft = "";
                this.render();
            };
            c.querySelector("#tm-meet-chat-send")?.addEventListener("click", sendMeetChat);
            c.querySelector("#tm-meet-chat-inp")?.addEventListener("keydown", (e) => { if (e.key === "Enter") sendMeetChat(); });

            // More menu tiles & breakout rooms
            c.querySelectorAll("[data-meet-action]").forEach((tile) => {
                tile.addEventListener("click", () => {
                    const act = tile.getAttribute("data-meet-action");
                    s.meetingDropdown = null;
                    if (act === "record" || act === "transcribe") {
                        s.isRecording = true;
                        if (act === "transcribe") s.transcriptOn = true;
                        this.render();
                        this.callbacks.onInfo("Záznam a přepis schůzky byl spuštěn.");
                        this.callbacks.onAction({ action: "meeting_feature", feature: "record" });
                    } else if (act === "breakout") {
                        s.breakoutPanelOpen = true;
                        s.peoplePanelOpen = false;
                        s.meetingChatOpen = false;
                        this.render();
                        this.callbacks.onAction({ action: "meeting_feature", feature: "breakout" });
                    } else if (act === "captions") {
                        s.captionsOn = !s.captionsOn;
                        this.render();
                    } else if (act === "timer") {
                        s.meetingTimerOn = !s.meetingTimerOn;
                        this.render();
                    } else {
                        this.render();
                        this.callbacks.onInfo("Funkce '" + act + "' byla zobrazena.");
                    }
                });
            });

            // Breakout rooms actions (m_teams_12)
            c.querySelector("#tm-breakout-add")?.addEventListener("click", () => {
                const n = s.breakoutRooms.length + 1;
                s.breakoutRooms.push({ id: "room_" + n, name: "Místnost " + n, members: [] });
                this.render();
            });
            const assignParticipants = (targetRoomIdx) => {
                const assigned = new Set();
                s.breakoutRooms.forEach((r) => r.members.forEach((m) => assigned.add(m)));
                const free = s.participants.filter((p) => !p.includes("Organizátor") && !assigned.has(p));
                if (!free.length) {
                    this.callbacks.onAction({ action: "meeting_feature", feature: "breakout_assign" });
                    this.callbacks.onInfo("Účastníci jsou již přiřazeni do místností.");
                    return;
                }
                if (typeof targetRoomIdx === "number" && s.breakoutRooms[targetRoomIdx]) {
                    s.breakoutRooms[targetRoomIdx].members.push(free[0]);
                } else {
                    free.forEach((p, idx) => {
                        s.breakoutRooms[idx % s.breakoutRooms.length].members.push(p);
                    });
                }
                this.render();
                this.callbacks.onInfo("Účastníci byli přiřazeni do skupinových místností.");
                this.callbacks.onAction({ action: "meeting_feature", feature: "breakout_assign" });
            };
            c.querySelector("#tm-breakout-assign-all")?.addEventListener("click", () => assignParticipants());
            c.querySelectorAll("[data-breakout-assign]").forEach((btn) => {
                btn.addEventListener("click", () => assignParticipants(Number(btn.getAttribute("data-breakout-assign"))));
            });
            c.querySelector("#tm-breakout-open")?.addEventListener("click", () => {
                s.breakoutRoomsOpen = !s.breakoutRoomsOpen;
                this.render();
                this.callbacks.onInfo(s.breakoutRoomsOpen ? "Skupinové místnosti byly otevřeny." : "Skupinové místnosti byly uzavřeny.");
            });

            // Share menu
            c.querySelector("#tm-share-audio-toggle")?.addEventListener("click", () => {
                s.includeAudioShare = !s.includeAudioShare;
                this.render();
            });
            c.querySelectorAll("[data-presenter-mode]").forEach((btn) => {
                btn.addEventListener("click", () => {
                    s.presenterMode = btn.getAttribute("data-presenter-mode");
                    this.render();
                });
            });
            c.querySelectorAll("[data-share-ppt]").forEach((item) => {
                item.addEventListener("click", () => {
                    s.sharedPpt = item.getAttribute("data-share-ppt");
                    s.slideIndex = 0;
                    s.meetingDropdown = null;
                    this.render();
                    this.callbacks.onAction({ action: "share_ppt_live", status: "started" });
                });
            });
            c.querySelectorAll("[data-share-screen]").forEach((item) => {
                item.addEventListener("click", () => {
                    s.meetingDropdown = null;
                    this.render();
                    if (this.mission?.id === "m_teams_1") {
                        this.callbacks.onMistake("Zvolil(a) jsi sdílení celé obrazovky/okna. Úkolem je nasdílet interaktivní prezentaci přes sekci 'PowerPoint Live' dole v nabídce Sdílet!");
                    } else {
                        this.callbacks.onInfo("Sdílení obrazovky bylo spuštěno.");
                    }
                });
            });
            c.querySelector("#tm-ppt-prev")?.addEventListener("click", () => {
                s.slideIndex = (s.slideIndex - 1 + SLIDES_DATA.length) % SLIDES_DATA.length;
                this.render();
            });
            c.querySelector("#tm-ppt-next")?.addEventListener("click", () => {
                s.slideIndex = (s.slideIndex + 1) % SLIDES_DATA.length;
                this.render();
            });
            c.querySelector("#tm-ppt-stop")?.addEventListener("click", () => {
                s.sharedPpt = null;
                this.render();
            });
        },

        openContextMenu(x, y, targetType, targetId) {
            const clampedX = Math.max(8, Math.min(x, window.innerWidth - 268));
            const clampedY = Math.max(8, Math.min(y, window.innerHeight - 360));
            this.state.contextMenu = { open: true, x: clampedX, y: clampedY, targetType, targetId, submenu: null };
            this.render();
        },

        openNotifModal(targetType, targetId) {
            let name = "Oznámení";
            let mode = "all";
            if (targetType === "team") {
                const tm = this.state.teamsList.find((t) => t.id === targetId);
                if (tm) { name = tm.name; mode = tm.notifMode || "all"; }
            } else if (targetType === "channel") {
                const info = this.findChannel(targetId);
                if (info) { name = info.channel.name; mode = info.channel.notifMode || (info.channel.muted ? "off" : "all"); }
            } else if (targetType === "chat") {
                const ch = this.state.chats.find((c) => c.id === targetId);
                if (ch) { name = ch.name; mode = ch.notifMode || (ch.muted ? "off" : "all"); }
            }
            this.state.notifModal = { open: true, targetType, targetId, targetName: name, mode };
            this.render();
        },

        handleContextMenuAction(actionName, targetType, targetId) {
            const s = this.state;

            if (targetType === "msg" || targetType === "post") {
                const found = this.findMessage(targetId);
                if (actionName === "pin_msg") {
                    this.pinMessage(targetId);
                } else if (actionName === "save_msg") {
                    this.saveMessage(targetId);
                } else if (actionName === "edit_msg" && found) {
                    s.editKey = targetId;
                    this.render();
                    this.container.querySelector("#tm-edit-inp")?.focus();
                } else if (actionName === "thread_reply" && found) {
                    if (found.type === "channel") {
                        s.activeInlineReplyKey = targetId;
                        s.inlineReplyDraft = "";
                    } else {
                        s.replyQuote = { key: targetId, author: found.obj.author, text: found.obj.text };
                    }
                    this.render();
                    this.container.querySelector(found.type === "channel" ? "#tm-inline-reply-inp" : "#tm-msg-input")?.focus();
                } else if (actionName === "delete_msg" && found) {
                    if (found.type === "channel") found.parent.posts.splice(found.idx, 1);
                    else found.parent.messages.splice(found.idx, 1);
                    this.render();
                    this.callbacks.onInfo("Zpráva byla smazána.");
                } else if (actionName === "mark_unread" && found) {
                    found.parent.unread = true;
                    this.render();
                    this.callbacks.onInfo("Označeno jako nepřečtené.");
                } else {
                    this.render();
                    this.callbacks.onInfo("Odkaz na zprávu byl zkopírován do schránky.");
                }
                return;
            }

            if (targetType === "activity") {
                const act = s.activities.find((a) => a.id === targetId);
                if (actionName === "act_toggle_read" && act) {
                    act.unread = !act.unread;
                    this.render();
                } else if (actionName === "act_jump" && act) {
                    s.activeRail = "chat";
                    s.selectedItemType = act.targetType;
                    s.selectedItemId = act.targetId;
                    this.render();
                } else if (actionName === "notif_settings") {
                    this.openNotifModal("team", "team_edu");
                }
                return;
            }

            if (actionName === "notif_settings") {
                this.openNotifModal(targetType === "header_channel" ? "channel" : targetType === "header_chat" ? "chat" : targetType, targetId);
                return;
            }
            if (actionName === "notif_mute_all") {
                this.render();
                this.callbacks.onInfo("Všechna oznámení byla ztlumena.");
                this.callbacks.onAction({ action: "notif_mute_all" });
                return;
            }

            if (targetType === "team") {
                if (actionName === "manage_members") {
                    s.membersTeamId = targetId;
                    this.render();
                    this.callbacks.onAction({ action: "manage_members", teamId: targetId });
                } else {
                    this.render();
                    this.callbacks.onInfo("Odkaz na tým byl zkopírován.");
                }
                return;
            }

            if (actionName === "schedule_meeting") {
                s.activeRail = "calendar";
                s.newEventModalOpen = true;
                this.render();
                return;
            }
            if (actionName === "share_screen_hdr") {
                s.meetNowPopupOpen = true;
                this.render();
                return;
            }

            const normType = targetType === "header_channel" ? "channel" : (targetType === "header_chat" ? "chat" : targetType);
            let targetObj = null;
            if (normType === "chat") targetObj = s.chats.find((c) => c.id === targetId);
            else {
                const info = this.findChannel(targetId);
                targetObj = info ? info.channel : null;
            }

            if (actionName === "mute" && targetObj) {
                targetObj.muted = !targetObj.muted;
                targetObj.notifMode = targetObj.muted ? "off" : "all";
                this.render();
                this.callbacks.onAction({ action: "mute_item", targetId, value: targetObj.muted ? "off" : "all" });
                if (this.mission?.id === "m_teams_0" && targetId !== "ch_kampane") {
                    this.callbacks.onMistake("Ztlumil(a) jsi '" + targetObj.name + "', ale v zadání máš ztlumit kanál s hlučnými notifikacemi (Kampaně)!");
                } else {
                    this.callbacks.onInfo(targetObj.muted ? "Položka '" + targetObj.name + "' byla ztlumena." : "Oznámení byla opět zapnuta.");
                }
            } else if (actionName === "mark_unread" && targetObj) {
                targetObj.unread = true;
                this.render();
                this.callbacks.onInfo("Položka '" + targetObj.name + "' byla označena jako nepřečtená.");
            } else if (actionName === "remove_section" && targetObj && normType === "chat") {
                targetObj.section = "chats";
                this.render();
                this.callbacks.onInfo("Položka byla odebrána z oddílu.");
            } else if (actionName === "hide") {
                this.render();
                this.callbacks.onInfo("Konverzace zůstává v ukázce viditelná.");
            } else {
                this.render();
                this.callbacks.onInfo("Akce byla zaznamenána.");
            }
        },

        sendMessage() {
            const inp = this.container.querySelector("#tm-msg-input");
            const txt = (inp ? inp.value : this.state.composerDraft).trim();
            if (!txt) return;

            const s = this.state;
            if (s.selectedItemType === "chat") {
                const ch = s.chats.find((c) => c.id === s.selectedItemId);
                if (!ch) return;
                const hadQuote = !!s.replyQuote;
                const quoteObj = s.replyQuote ? { author: s.replyQuote.author, text: s.replyQuote.text } : null;
                ch.messages.push({ author: "Já", time: "Právě teď", text: txt, mine: true, seen: false, quote: quoteObj, reactions: [] });
                s.composerDraft = "";
                s.replyQuote = null;
                this.render();
                if (hadQuote) {
                    this.callbacks.onAction({ action: "thread_reply", targetId: quoteObj ? ch.id : "", text: txt });
                }
            } else {
                const info = this.findChannel(s.selectedItemId);
                if (info) {
                    info.channel.posts.push({
                        author: "Já",
                        time: "Právě teď",
                        title: s.composerSubject.trim() || "Nový příspěvek",
                        body: txt,
                        reactions: []
                    });
                }
                s.composerDraft = "";
                s.composerSubject = "";
                s.channelComposerOpen = false;
                this.render();
            }

            const area = this.container.querySelector("#tm-messages-area");
            if (area) area.scrollTop = area.scrollHeight;
        }
    };
})();
