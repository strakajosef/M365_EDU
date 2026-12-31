/**
 * ============================================================================
 * PRŮVODCE FUNKCEMI – PROČ JE DOBRÉ DANOU FUNKCI UMĚT (mission-guides-data.js)
 * ============================================================================
 * Tento soubor slouží pro snadnou správu a úpravu vysvětlujících karet,
 * které se otevírají v překryvném okně přímo v aplikaci po kliknutí na
 * druhého moderátora ve Volném tréninku a Režimu učení.
 *
 * JAK PŘIDAT NEBO UPRAVIT ZÁZNAM:
 *   - Klíčem objektu je `id` úkolu ze souboru `missions-data.js`
 *     (např. "m_copilot_0", "m_outlook_0", "m_teams_0", ...).
 *   - Každý záznam může obsahovat následující pole:
 *       title       : (volitelné) nadpis okna; když chybí, použije se téma úkolu
 *       description : krátký popis, co funkce dělá (text nebo pole odstavců)
 *       benefits    : seznam důvodů (pole textů), proč je výhodné funkci používat
 *       videos      : pole odkazů na videa ve tvaru { title: "Název", url: "https://..." }
 *       links       : pole dalších užitečných odkazů { title: "Název", url: "https://..." }
 * ============================================================================
 */

window.MISSION_GUIDES = {
    // ========================================================================
    // MICROSOFT COPILOT (11 úkolů)
    // ========================================================================
    m_copilot_0: {
        title: "Shrnutí textu a knihovna promptů v Copilotu",
        description: [
            "Copilot dokáže během několika sekund zpracovat dlouhé dokumenty, zápisy z porad nebo e-mailová vlákna a vytáhnout z nich klíčové body a akční úkoly.",
            "Knihovna promptů navíc uchovává osvědčená zadání a dříve vytvořené výstupy, takže je nemusíš pokaždé vymýšlet od začátku."
        ],
        benefits: [
            "Ušetří desítky minut při čtení dlouhých zápisů z porad a e-mailových konverzací.",
            "Snižuje riziko, že přehlédneš důležitý úkol, termín nebo rozhodnutí.",
            "Díky uloženým promptům a výstupům získáš konzistentnější výsledky a rychlejší práci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/get-started-with-microsoft-365-copilot-library" }
        ]
    },
    m_copilot_1: {
        title: "Tvorba agentů a dohledání návodu k IT chybě",
        description: "Specializovaní agenti v Copilotu pracují nad konkrétním firemním tématem, dokumentací nebo pravidly, takže dávají přesnější odpovědi než obecný chat.",
        benefits: [
            "Rychleji najdeš ověřený postup k opakujícím se otázkám nebo technickým chybám.",
            "Nemusíš pokaždé znovu vysvětlovat firemní kontext ani pravidla týmu.",
            "Umožňuje sdílet užitečného pomocníka s kolegy v celém týmu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/build-your-own-agent-with-microsoft-365-copilot" }
        ]
    },
    m_copilot_2: {
        title: "Připojení obsahu, analýza dat a tvorba HTML aplikací",
        description: "Do konverzace s Copilotem můžeš přímo připojit vlastní soubor z disku nebo z cloudu a nechat ho nad ním provést rozbor, shrnutí nebo návrh šablony.",
        benefits: [
            "Copilot odpovídá přímo na základě tvých reálných dat, nikoli jen obecných znalostí.",
            "Během chvíle získáš přehled trendů, odchylek i srozumitelné shrnutí pro vedení.",
            "Z podkladů lze rychle vytvořit interaktivní HTML šablonu nebo přehledovou stránku."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/get-started-with-create-in-the-microsoft-365-copilot-app" }
        ]
    },
    m_copilot_3: {
        title: "Práce s výstupy a šablonami v Knihovně Copilot",
        description: "Knihovna Copilot uchovává vygenerované materiály, přehledy a šablony na jednom místě, takže se k nim můžeš kdykoli vrátit a znovu je použít.",
        benefits: [
            "Nemusíš znovu psát stejné prompty ani hledat staré konverzace v historii chatu.",
            "Osvědčené šablony a přehledy máš po ruce pro opakované týmové úkoly.",
            "Udržuješ pořádek ve výstupech vytvořených s pomocí AI."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/use-branded-templates-in-the-microsoft-365-copilot-app" }
        ]
    },
    m_copilot_4: {
        title: "Generování textu s Copilotem",
        description: "Copilot umí rychle vytvořit první návrh pozvánky, e-mailu, oznámení nebo článku podle stručného zadání.",
        benefits: [
            "Odstraňuje syndrom prázdné stránky – místo psaní od nuly jen upravíš hotový návrh.",
            "Pomůže přizpůsobit tón textu pro kolegy, zákazníky nebo vedení.",
            "Výrazně zkracuje čas potřebný na běžnou každodenní komunikaci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/outlook/copilot-tutorial-draft-an-email" }
        ]
    },
    m_copilot_5: {
        title: "Šablony a knihovna promptů",
        description: "Knihovna promptů nabízí připravená a odzkoušená zadání rozdělená podle rolí a situací, ze kterých lze rovnou vycházet.",
        benefits: [
            "Ukáže ti nové způsoby, jak Copilota využít v každodenní práci.",
            "Nemusíš složitě vymýšlet formulace – hotový prompt jen upravíš pro svůj úkol.",
            "Pomáhá rychle získávat kvalitnější a použitelnější odpovědi."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/use-branded-templates-in-the-microsoft-365-copilot-app" }
        ]
    },
    m_copilot_6: {
        title: "Formulace kvalitního zadání (promptu)",
        description: "Kvalita odpovědi z Copilota přímo závisí na tom, jak přesně uvedeš cíl, kontext, cílovou skupinu a požadovaný formát výstupu.",
        benefits: [
            "Získáš přesný výsledek už na první pokus bez zdlouhavého upřesňování.",
            "Omezíš obecné fráze a nepřesné nebo příliš dlouhé odpovědi.",
            "Jde o základní dovednost pro efektivní spolupráci s jakoukoli AI."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/write-a-great-prompt-in-microsoft-365-copilot" }
        ]
    },
    m_copilot_7: {
        title: "Analýza dat pomocí Copilota",
        description: "Copilot dokáže z tabulek a číselných přehledů rychle vyčíst hlavní trendy, porovnat období a upozornit na neobvyklé hodnoty.",
        benefits: [
            "Zrychluje vyhodnocení prodejů, nákladů i provozních statistik bez složitých vzorců.",
            "Pomáhá přeložit tabulky do srozumitelných bodů pro prezentace a porady.",
            "Snižuje chybovost při ručním procházení velkých objemů dat."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/get-started-with-analyst-in-microsoft-365-copilot" }
        ]
    },
    m_copilot_8: {
        title: "Dohledání návodu k IT chybě",
        description: "Při výskytu neznámé chybové hlášky můžeš pomocí Copilota rychle zjistit pravděpodobnou příčinu a bezpečný postup řešení.",
        benefits: [
            "Často vyřešíš drobný problém během minuty bez čekání na odpověď podpory.",
            "Získáš srozumitelný návod krok za krokem místo nepřehledných fór.",
            "Když je potřeba zásah IT, dokážeš lépe popsat příčinu i co už jsi vyzkoušel(a)."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/how-web-search-works-in-microsoft-365-copilot-chat-and-agents" }
        ]
    },
    m_copilot_9: {
        title: "Tvorba vlastních agentů v Copilotu",
        description: "Vlastní agent ti umožní vytvořit specializovaného asistenta s pevnými instrukcemi a zdroji znalostí pro konkrétní proces nebo tým.",
        benefits: [
            "Automatizuje odpovídání na opakované dotazy k interním postupům a dokumentaci.",
            "Udržuje jednotnou kvalitu odpovědí pro nováčky i zkušené kolegy.",
            "Šetří čas odborníkům, kteří nemusí stále dokola řešit stejné otázky."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/get-started-with-agents-in-the-microsoft-365-copilot-app" }
        ]
    },
    m_copilot_10: {
        title: "Vytváření jednoduchých HTML aplikací",
        description: "Copilot umí podle popisu vygenerovat funkční jednoúčelovou webovou stránku (např. formulář, kalkulačku nebo jednoduchý přehled) v HTML.",
        benefits: [
            "Umožní rychle vytvořit praktický interní nástroj i bez pokročilé znalosti programování.",
            "Hodí se pro rychlé prototypy, evidenci nebo interaktivní návody.",
            "Šetří čas při ověřování nápadu před případným zadáním profesionálního vývoje."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft 365 Copilot", url: "https://support.microsoft.com/cs-cz/microsoft-365-copilot/create-content-using-microsoft-365-copilot-chat" }
        ]
    },

    // ========================================================================
    // MICROSOFT ONEDRIVE & SHAREPOINT (6 úkolů)
    // ========================================================================
    m_onedrive_0: {
        title: "Ukládání souborů na OneDrive místo lokálního disku",
        description: [
            "OneDrive je osobní cloudové úložiště v Microsoft 365, které udržuje pracovní soubory bezpečně uložené a automaticky synchronizované mezi zařízeními.",
            "Místo posílání příloh e-mailem můžeš jednoduše sdílet odkaz na jeden aktuální dokument."
        ],
        benefits: [
            "O svá data nepřijdeš ani při poruše, krádeži nebo výměně notebooku.",
            "K souborům máš přístup odkudkoli (z webu, mobilu i jiného počítače).",
            "Automatické ukládání a historie verzí umožňují kdykoli se vrátit ke starší verzi souboru."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneDrive", url: "https://support.microsoft.com/cs-cz/onedrive/upload-and-save-files-and-folders-to-onedrive" }
        ]
    },
    m_onedrive_1: {
        title: "Vyhledávání dokumentů na OneDrive",
        description: "Vyhledávání na OneDrive prohledává názvy souborů i jejich obsah, včetně filtrů podle typu souboru, autora nebo data úpravy.",
        benefits: [
            "Najdeš potřebný dokument během vteřin i bez pamatování přesné složky.",
            "Šetří čas oproti ručnímu proklikávání desítek podsložek.",
            "Pomáhá předcházet zbytečnému vytváření duplicitních souborů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneDrive", url: "https://support.microsoft.com/cs-cz/onedrive/find-lost-or-missing-files-in-onedrive" }
        ]
    },
    m_onedrive_2: {
        title: "Sdílení odkazů a nastavení oprávnění bez duplicit",
        description: "Sdílení pomocí odkazu s nastavenými právy (pouze čtení nebo úpravy) umožňuje všem pracovat nad jedinou aktuální verzí souboru.",
        benefits: [
            "Konec nepřehledných kopií typu 'smlouva_final_v2_opraveno.docx' v e-mailech.",
            "Máš plnou kontrolu nad tím, kdo může soubor zobrazit nebo upravovat.",
            "Oprávnění můžeš kdykoli změnit nebo zrušit, což zvyšuje bezpečnost firemních dat."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneDrive", url: "https://support.microsoft.com/cs-cz/onedrive/share-files-and-folders-in-microsoft-onedrive" }
        ]
    },
    m_onedrive_3: {
        title: "Práce se sdílenými knihovnami (Work/School / SharePoint)",
        description: "Týmové knihovny na SharePointu (přístupné i z OneDrive) jsou určené pro dokumenty, které patří celé skupině nebo oddělení, nikoli jednomu uživateli.",
        benefits: [
            "Soubory zůstávají bezpečně dostupné týmu i při odchodu nebo nemoci kolegy.",
            "Všichni spolupracovníci mají jednu společnou a přehlednou strukturu dokumentů.",
            "Snadné propojení s kanály v Microsoft Teams."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneDrive", url: "https://support.microsoft.com/cs-cz/onedrive/create-a-new-shared-library-from-onedrive-for-work-or-school" }
        ]
    },
    m_onedrive_4: {
        title: "Historie verzí (verzování) na OneDrive",
        description: "OneDrive automaticky ukládá předchozí verze dokumentů a dovoluje si je kdykoli zobrazit nebo obnovit.",
        benefits: [
            "Zachrání tě při nechtěném přepsání nebo smazání důležité části souboru.",
            "Vidíš, kdo a kdy provedl poslední úpravy v dokumentu.",
            "Nemusíš si ručně zakládat záložní kopie pro každou větší změnu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneDrive", url: "https://support.microsoft.com/cs-cz/onedrive/restore-a-previous-version-of-a-file-stored-in-onedrive" }
        ]
    },
    m_onedrive_5: {
        title: "Uložení dokumentu přímo do cloudu OneDrive",
        description: "Uložení souboru přímo do cloudového úložiště OneDrive zajistí, že je dokument okamžitě chráněný a připravený ke sdílení i týmové spolupráci.",
        benefits: [
            "Eliminuje riziko ztráty práce uložené pouze na ploše nebo v lokálních složkách.",
            "Umožňuje okamžité automatické ukládání změn a bezpečné zálohování.",
            "Zjednodušuje pozdější sdílení z Outlooku i z Microsoft Teams."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneDrive", url: "https://support.microsoft.com/cs-cz/onedrive/upload-and-save-files-and-folders-to-onedrive" }
        ]
    },

    // ========================================================================
    // MICROSOFT TEAMS (15 úkolů)
    // ========================================================================
    m_teams_0: {
        title: "Správa oznámení a orientace v týmech a kanálech",
        description: [
            "Správné nastavení oznámení a používání přehledné struktury týmů a kanálů v MS Teams ti umožní soustředit se na podstatnou práci, aniž by ti unikly důležité zprávy.",
            "Můžeš si ztlumit hlučné konverzace, sledovat klíčové kanály a držet komunikaci oddělenou podle témat."
        ],
        benefits: [
            "Méně rušení během dne – soustředíš se jen na zprávy, které skutečně potřebují tvou pozornost.",
            "Rychlejší dohledávání informací díky správnému oddělení chatů a tematických kanálů.",
            "Snazší spolupráce v týmu, protože všichni vidí stejný kontext na jednom místě."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/notifications-settings/manage-notifications-in-microsoft-teams" }
        ]
    },
    m_teams_1: {
        title: "PowerPoint Live – interaktivní prezentace ve schůzce",
        description: "PowerPoint Live sdílí samotnou prezentaci přímo uvnitř Teams, takže prezentující vidí své poznámky, náhled dalších snímků i účastníky.",
        benefits: [
            "Šetří přenosové pásmo a vypadá profesionálněji než sdílení celé obrazovky.",
            "Posluchači si mohou klikat na odkazy ve slidech a (pokud to povolíš) procházet snímky vlastním tempem.",
            "Můžeš snadno předat řízení prezentace kolegovi bez přepínání sdílení."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/powerpoint/present-from-powerpoint-live-in-microsoft-teams" }
        ]
    },
    m_teams_2: {
        title: "Plánování schůzky a kontrola dostupnosti účastníků",
        description: "Pomocník pro plánování a anketa o čase v Teams okamžitě ukážou, kdy mají všichni potřební účastníci volno.",
        benefits: [
            "Konec zdlouhavého ping-pongu e-mailů typu 'kdy se vám to hodí?'.",
            "Minimalizuje konflikty v kalendářích a nutnost schůzky přeplánovávat.",
            "U velkých týmů nebo externích hostů pomáhá rychle najít termín hlasováním."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/meetings/schedule-a-meeting-in-microsoft-teams" }
        ]
    },
    m_teams_3: {
        title: "Moderování velkých schůzek – záznam a skupinové místnosti",
        description: "U větších online schůzek můžeš zapnout nahrávání a rozdělit účastníky do menších skupinových místností (Breakout rooms) pro diskuzi.",
        benefits: [
            "Záznam umožní zhlédnout schůzku i kolegům, kteří se nemohli připojit.",
            "Skupinové místnosti udrží účastníky aktivní a zlepší výsledky workshopů i školení.",
            "Moderátor má kontrolu nad průběhem, časem i návratem všech do hlavní místnosti."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/meetings/tips-for-producing-large-meetings-and-events-in-microsoft-teams" }
        ]
    },
    m_teams_4: {
        title: "Vlákna a reakce v chatu a kanálech",
        description: "Odpovídání do vláken udržuje diskuzi k jednomu tématu pohromadě a reakce pomocí smajlíků rychle potvrdí přečtení bez zahlcení chatu.",
        benefits: [
            "Kanál zůstává přehledný i při mnoha paralelních tématech.",
            "Místo desítek zpráv 'OK' nebo 'děkuji' stačí jedno kliknutí na reakci.",
            "Noví členové snadno dohledají celý průběh rozhodnutí u konkrétního tématu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/teams-channels/follow-threads-in-microsoft-teams" }
        ]
    },
    m_teams_5: {
        title: "Úprava vlastní zprávy v Teams",
        description: "Odeslanou zprávu v chatu nebo kanálu můžeš kdykoli upravit a opravit překlep, zapomenutý odkaz nebo nejasnost.",
        benefits: [
            "Nemusíš posílat další opravnou zprávu, která zbytečně pípne všem kolegům.",
            "Konverzace zůstává čistá, přesná a snadno čitelná.",
            "Ušetří nedorozumění při sdílení důležitých termínů nebo odkazů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/chat/edit-or-delete-a-sent-message-in-microsoft-teams" }
        ]
    },
    m_teams_6: {
        title: "Vyhledávání v Microsoft Teams",
        description: "Horní vyhledávací lišta v Teams prohledává zprávy, lidi, týmy, kanály i sdílené soubory s možností přesného filtrování.",
        benefits: [
            "Najdeš starou informaci nebo soubor během vteřiny bez dlouhého scrollování.",
            "Filtry podle osoby, typu obsahu nebo kanálu okamžitě zúží výsledky.",
            "Šetří čas kolegům, kterých se nemusíš znovu ptát na už poslané údaje."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/chat/search-for-messages-and-more-in-microsoft-teams" }
        ]
    },
    m_teams_7: {
        title: "Připnutí důležité zprávy v kanálu",
        description: "Připnutím zprávy ji zvýrazníš v informacích kanálu, takže se k ní každý člen týmu snadno dostane i po týdnech.",
        benefits: [
            "Klíčové pokyny, odkazy a rozhodnutí nezapadnou pod novými zprávami.",
            "Nováčci v týmu hned vidí nejdůležitější informace na jednom místě.",
            "Snižuje počet opakovaných dotazů na stejné věci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/chat/pin-a-chat-message-to-the-top-of-a-chat-in-microsoft-teams" }
        ]
    },
    m_teams_8: {
        title: "Sdílení souboru v Teams",
        description: "Soubor sdílený přes Teams se ukládá na cloud (OneDrive nebo SharePoint týmu) a kolegové v konverzaci pracují přímo nad odkazem.",
        benefits: [
            "Všichni mají přístup k jedné aktuální verzi souboru bez duplicit.",
            "Umožňuje společné úpravy v reálném čase přímo z prostředí Teams.",
            "Všechny podklady zůstávají navázané na příslušnou konverzaci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/files/share-files-in-microsoft-teams" }
        ]
    },
    m_teams_9: {
        title: "Správa oznámení týmu a kanálů",
        description: "Nastavení oznámení na úrovni jednotlivých kanálů ti umožní odlišit kritické informace od běžného provozního šumu.",
        benefits: [
            "Pomáhá udržet koncentraci a předchází únavě z neustálých notifikací.",
            "Důležité zmínky a vybrané kanály přitom stále spolehlivě uvidíš.",
            "Přizpůsobíš si Teams přesně podle svých priorit a role."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/notifications-settings/manage-notifications-in-microsoft-teams" }
        ]
    },
    m_teams_10: {
        title: "Ovládání online schůzky – kamera, mikrofon a zvednutí ruky",
        description: "Základní ovládací prvky schůzky v Teams umožňují plynule spravovat vlastní zvuk, obraz a přihlásit se o slovo zvednutím ruky.",
        benefits: [
            "Zamezí rušivým zvukům na pozadí i nechtěnému skákání do řeči.",
            "Zvednutá ruka dá moderátorovi jasný přehled, kdo chce reagovat.",
            "Zvyšuje kulturu a srozumitelnost online porad."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/meetings/join-a-meeting-in-microsoft-teams" }
        ]
    },
    m_teams_11: {
        title: "Záznam online schůzky v Teams",
        description: "Nahrávání schůzky zachytí obraz, zvuk i sdílenou prezentaci a po skončení je bezpečně uloží pro oprávněné účastníky.",
        benefits: [
            "Kolegové, kteří se nemohli zúčastnit, si schůzku pustí zpětně ve vlastním tempu.",
            "Ušetří čas při vytváření zápisu a umožňuje přesně ověřit, co zaznělo.",
            "Skvěle funguje pro opakovaná školení a zaškolování nováčků."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/meetings/start-stop-and-find-meeting-recordings-in-microsoft-teams" }
        ]
    },
    m_teams_12: {
        title: "Skupinové místnosti (Breakout rooms)",
        description: "Funkce skupinových místností rozdělí velkou online schůzku do menších diskuzních pokojů a poté všechny vrátí zpět do hlavního sálu.",
        benefits: [
            "Podporuje aktivní zapojení účastníků, kteří by ve velké skupině mlčeli.",
            "Ideální pro brainstorming, týmovou práci a interaktivní školení.",
            "Organizátor může kdykoli procházet mezi místnostmi a řídit časový limit."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/meetings/manage-breakout-rooms-in-microsoft-teams" }
        ]
    },
    m_teams_13: {
        title: "Správa členů týmu a jejich rolí",
        description: "Vlastníci týmu mohou přidávat a odebírat členy, měnit role (vlastník / člen) a udržovat přístupy v souladu s aktuální realitou.",
        benefits: [
            "Zajišťuje, že k týmovým souborům a debatám mají přístup jen ti, kteří ho skutečně potřebují.",
            "Správné přidělení rolí chrání nastavení týmu před nechtěnými změnami.",
            "Usnadňuje rychlé zapojení nových kolegů do rozjetého projektu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/teams-channels/manage-team-settings-and-permissions-in-microsoft-teams" }
        ]
    },
    m_teams_14: {
        title: "Moderování velké schůzky – práce se seznamem účastníků",
        description: "Panel účastníků dává organizátorovi přehled o připojených lidech, pořadí zvednutých rukou a možnost ztlumit rušivé mikrofony.",
        benefits: [
            "Udržuje velkou schůzku plynulou a pod kontrolou i při desítkách účastníků.",
            "Rychle vyřeší šum z neztišeného mikrofonu bez zdržování programu.",
            "Pomáhá spravedlivě předávat slovo v pořadí, jak se lidé hlásili."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Teams", url: "https://support.microsoft.com/cs-cz/teams/meetings/use-meeting-controls-in-microsoft-teams" }
        ]
    },

    // ========================================================================
    // MICROSOFT OUTLOOK (15 úkolů)
    // ========================================================================
    m_outlook_0: {
        title: "Automatické odpovědi (Mimo kancelář) a e-mailový podpis",
        description: [
            "Automatická odpověď informuje kolegy i externí partnery, kdy nejsi k zastižení a na koho se obrátit v naléhavých případech.",
            "Jednotný e-mailový podpis zase zajišťuje, že příjemci vždy snadno najdou tvé kontaktní údaje a roli ve firmě."
        ],
        benefits: [
            "Odesílatelé hned vědí, kdy mohou čekat reakci, což snižuje počet urgencí.",
            "Zastupující kolega je jasně uveden, takže se provoz nezastaví ani během dovolené.",
            "Profesionální podpis šetří čas a pomáhá udržet jednotnou firemní komunikaci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/mail/how-to-set-up-out-of-office-automatic-replies-in-outlook" }
        ]
    },
    m_outlook_1: {
        title: "Pravidla (Rules), kategorie a úkol z e-mailu",
        description: "Pravidla v Outlooku automaticky třídí příchozí poštu do složek nebo přiřazují kategorie a z důležitého e-mailu jedním krokem uděláš úkol.",
        benefits: [
            "Udržuje doručenou poštu čistou a automaticky odsouvá rutinní notifikace.",
            "Převod e-mailu na úkol zajistí, že na závazek z pošty nezapomeneš.",
            "Barevné kategorie zrychlují orientaci v prioritách na první pohled."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/mail/manage-email-messages-by-using-rules-in-outlook" }
        ]
    },
    m_outlook_2: {
        title: "Kalendář, rezervace místností a Pomocník pro plánování",
        description: "Pomocník pro plánování v kalendáři Outlooku propojuje dostupnost kolegů i zasedacích místností do jediného přehledného náhledu.",
        benefits: [
            "Vyhneš se kolizi termínů i dvojité rezervaci stejné zasedačky.",
            "Rychle najdeš vhodný čas pro celou skupinu bez zbytečného psaní e-mailů.",
            "Všechny informace o místnosti i online odkazu jsou rovnou v pozvánce."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/calendar/introduction-to-the-outlook-calendar" }
        ]
    },
    m_outlook_3: {
        title: "Šablony e-mailů (*.oft) a údržba schránky",
        description: "Uložené šablony e-mailů uchovávají předvyplněný text, předmět i formátování pro často posílané zprávy.",
        benefits: [
            "Šetří čas při odesílání opakovaných odpovědí, pozvánek a hlášení.",
            "Snižuje riziko překlepů a zapomenutí důležité informace.",
            "Udržuje komunikaci profesionální a konzistentní."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/create-email-templates-in-outlook" }
        ]
    },
    m_outlook_4: {
        title: "Přikládání souborů (přednostně z cloudu)",
        description: "Outlook umožňuje přiložit nejen klasickou přílohu z disku, ale i moderní cloudový odkaz z OneDrive nebo SharePointu.",
        benefits: [
            "Příjemci vždy vidí nejnovější verzi dokumentu bez zaplňování schránky velkými soubory.",
            "Nevznikají zmatky z více rozdílných kopií téhož souboru.",
            "Umožňuje kdykoli upravit oprávnění přístupu k nasdílenému dokumentu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/mail/add-pictures-or-attach-files-to-emails-in-outlook" }
        ]
    },
    m_outlook_5: {
        title: "Třídění a kategorizace e-mailů",
        description: "Pomocí složek a barevných kategorií si můžeš příchozí poštu přehledně označit podle projektu, klienta nebo priority.",
        benefits: [
            "Rychleji rozlišíš, co vyžaduje okamžitou akci a co počká.",
            "Snadněji dohledáš všechny zprávy k jednomu tématu na jediném místě.",
            "Snižuje stres z nepřehledné doručené pošty."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/mail/create-and-assign-color-categories-in-outlook" }
        ]
    },
    m_outlook_6: {
        title: "Rychlé vyhledávání e-mailů",
        description: "Vyhledávací pole v Outlooku umožňuje hledat podle odesílatele, předmětu, textu i přítomnosti přílohy napříč všemi složkami.",
        benefits: [
            "Dohledáš důležitou informaci nebo potvrzení z minulých měsíců během chvilky.",
            "Šetří čas oproti ručnímu procházení a třídění desítek složek.",
            "S jednoduchými filtry se přesně trefíš i do velké schránky."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/getstarted/how-to-search-in-outlook" }
        ]
    },
    m_outlook_7: {
        title: "Používání šablon e-mailů",
        description: "Šablony e-mailů ti dovolí jedním kliknutím vložit připravenou strukturu zprávy, kterou jen krátce doplníš.",
        benefits: [
            "Výrazně zrychluje vyřizování opakujících se požadavků.",
            "Pomáhá nezapomenout žádný důležitý bod nebo údaj.",
            "Zaručuje jednotnou a přehlednou komunikaci směrem ke kolegům i klientům."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/create-stationery-for-email-messages" }
        ]
    },
    m_outlook_8: {
        title: "Orientace v kalendáři Outlooku",
        description: "Přepínání zobrazení (den, pracovní týden, týden, měsíc) a práce s událostmi ti dávají jasný přehled o tvém čase.",
        benefits: [
            "Lépe si rozplánuješ schůzky i bloky pro soustředěnou práci.",
            "Včas odhalíš kolize a přetížení konkrétních dnů.",
            "Udržuješ si přesný přehled o termínech a odpovědnostech."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/calendar/introduction-to-the-outlook-calendar" }
        ]
    },
    m_outlook_9: {
        title: "Moje šablony (My Templates) v Outlooku",
        description: "Doplněk Moje šablony ukládá krátké textové odpovědi přímo v editoru zprávy a vkládá je na jedno kliknutí.",
        benefits: [
            "Nejrychlejší způsob, jak odpovídat na časté otázky bez kopírování z jiných e-mailů.",
            "Šablony máš dostupné přímo vedle rozepsaného e-mailu.",
            "Ideální pro potvrzení, odkazy na návody nebo standardní instrukce."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/create-email-templates-in-outlook" }
        ]
    },
    m_outlook_10: {
        title: "Diktování e-mailu hlasem",
        description: "Funkce diktování převádí mluvenou řeč přímo na psaný text v těle e-mailu.",
        benefits: [
            "Umožní rychle nadiktovat delší zprávu, když se ti nechce nebo nemůže psát na klávesnici.",
            "Pomáhá zachytit myšlenky přirozeně a rychleji než klasickým psaním.",
            "Skvěle se hodí i pro uživatele se zrakovým nebo pohybovým omezením."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/accessibility/outlook/dictate-your-emails-in-outlook" }
        ]
    },
    m_outlook_11: {
        title: "Pokročilé filtry a vyhledávání v Outlooku",
        description: "Kombinace více podmínek (odesílatel, složka, datum, příloha, stav přečtení) přesně najde i zapomenuté e-maily.",
        benefits: [
            "Ušetří dlouhé minuty hledání ve schránce s tisíci zpráv.",
            "Okamžitě odfiltruje např. jen nepřečtené zprávy s přílohou od konkrétní osoby.",
            "Usnadňuje pravidelnou kontrolu a úklid pošty."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/use-outlook-s-built-in-search-filters" }
        ]
    },
    m_outlook_12: {
        title: "Rezervace schůzek přes Microsoft Bookings",
        description: "Microsoft Bookings umožňuje kolegům či klientům vybrat si volný termín z tvé nabídky bez složitého domlouvání.",
        benefits: [
            "Eliminuje nekonečné e-maily o tom, který den a hodina se komu hodí.",
            "Automaticky hlídá tvůj kalendář a odesílá potvrzení i připomenutí.",
            "Vytváří profesionální dojem při plánování konzultací a pohovorů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/calendar/schedule-a-meeting-or-event-in-outlook" }
        ]
    },
    m_outlook_13: {
        title: "Správa kalendářů a jejich sdílení",
        description: "Sdílení kalendáře s kolegy a nastavování úrovně podrobností usnadňuje plánování i vzájemné zastupování.",
        benefits: [
            "Tým hned vidí, kdy jsi k dispozici, aniž bys musel(a) sdílet citlivé detaily.",
            "Ulehčuje práci asistentům i kolegům, kteří tě zastupují v době nepřítomnosti.",
            "Zrychluje domlouvání schůzek napříč odděleními."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/training/share-your-calendar-in-outlook" }
        ]
    },
    m_outlook_14: {
        title: "Archivace a údržba poštovní schránky",
        description: "Archivace přesouvá staré, ale stále důležité zprávy z hlavní doručené pošty do přehledného archivu bez jejich smazání.",
        benefits: [
            "Udržuje schránku rychlou, přehlednou a v bezpečí před zaplněním kvóty.",
            "Starší e-maily zůstávají kdykoli dohledatelné, když je potřebuješ zpětně.",
            "Pomáhá nastavit zdravou hygienu každodenní práce s poštou."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Outlook", url: "https://support.microsoft.com/cs-cz/outlook/mail/archive-in-outlook-for-windows" }
        ]
    },

    // ========================================================================
    // MICROSOFT ONENOTE (11 úkolů)
    // ========================================================================
    m_onenote_0: {
        title: "Zápisky, sekce a stránky v OneNote",
        description: [
            "OneNote funguje jako digitální poznámkový blok rozdělený do oddílů (sekcí) a stránek, kde máš všechny poznámky, tabulky, odkazy i soubory na jednom místě.",
            "Na rozdíl od rozptýlených textových souborů a papírů lze v OneNote okamžitě fulltextově vyhledávat."
        ],
        benefits: [
            "Všechny poznámky z porad, školení i projektů najdeš během vteřiny přes vyhledávání.",
            "Přehledná struktura (blok → oddíl → stránka) udržuje pořádek i u velkých témat.",
            "Poznámky jsou synchronizované napříč počítačem, webem i mobilem."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/start-using-onenote" }
        ]
    },
    m_onenote_1: {
        title: "Vkládání textu, obrázků a odkazů",
        description: "Stránka v OneNote funguje jako volné plátno, na které můžeš libovolně kombinovat text, screenshoty, obrázky i aktivní odkazy.",
        benefits: [
            "Návody a zápisy jsou názornější díky kombinaci textu a obrázků na jedné stránce.",
            "Nemusíš si pamatovat, kde jsou uložené podpůrné odkazy a snímky obrazovky.",
            "Vše se snadno formátuje a upravuje podle potřeby."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/insert-a-table" }
        ]
    },
    m_onenote_2: {
        title: "Vyhledávání v poznámkách OneNote",
        description: "Vyhledávání v OneNote dokáže najít klíčové slovo napříč stránkami, oddíly i celými poznámkovými bloky – a dokonce umí číst text z obrázků.",
        benefits: [
            "Okamžitě najdeš i několik měsíců starou poznámku z porady nebo školení.",
            "Nemusíš si přesně pamatovat, do jakého oddílu sis informaci zapsal(a).",
            "Šetří čas při opakovaném dohledávání údajů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/search-notes-in-onenote" }
        ]
    },
    m_onenote_3: {
        title: "Struktura poznámkových bloků",
        description: "Smysluplné rozdělení na samostatné bloky (např. osobní, týmové, projektové) tvoří pevný základ přehledného digitálního archivu.",
        benefits: [
            "Snadno sdílíš celý projektový blok, aniž bys odhalil(a) osobní poznámky.",
            "Logické členění usnadňuje orientaci i novým kolegům v týmu.",
            "Zabraňuje vzniku jednoho chaotického bloku se stovkami stránek."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/format-notes-in-onenote" }
        ]
    },
    m_onenote_4: {
        title: "Organizace úkolů a značek v OneNote",
        description: "Zaškrtávací políčka a značky (úkol, důležité, otázka) promění obyčejné zápisky v přehledný akční seznam.",
        benefits: [
            "Na první pohled poznáš, co z porady zbývá ještě vyřídit.",
            "Značky umožňují rychle zvýraznit klíčové body a otevřené otázky.",
            "Můžeš si přímo ze zápisu vytvářet navazující úkoly pro Outlook/To Do."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/create-a-new-section" }
        ]
    },
    m_onenote_5: {
        title: "Vkládání souborů do poznámek OneNote",
        description: "Do stránky OneNote lze připojit přímo dokument jako přílohu nebo jako výtisk, takže máš podklady i poznámky vedle sebe.",
        benefits: [
            "Všechny podklady ke konkrétní schůzce nebo projektu drží pohromadě.",
            "Už nemusíš přepínat mezi složkami na disku a zápisníkem.",
            "Výtisk dokumentu dovoluje dopisovat poznámky přímo vedle jeho obsahu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/insert-or-attach-files-to-notes" }
        ]
    },
    m_onenote_6: {
        title: "Sdílení poznámkového bloku s týmem",
        description: "Sdílený blok v OneNote umožňuje více lidem současně doplňovat poznámky, zápisy i podklady bez posílání souborů.",
        benefits: [
            "Celý tým pracuje nad jednou živou znalostní bází.",
            "Změny se synchronizují automaticky a všichni vidí aktuální stav.",
            "Skvěle se hodí pro týmové manuály, zápisy z porad i onboarding nováčků."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/how-to-share-a-onenote-notebook" }
        ]
    },
    m_onenote_7: {
        title: "Šablony schůzek a stránek v OneNote",
        description: "Šablony předpřipraví strukturu stránky (téma, účastníci, body k projednání, úkoly), kterou použiješ opakovaně.",
        benefits: [
            "Každý zápis z porady má jednotnou a srozumitelnou podobu.",
            "Šetří čas při přípravě i vyhodnocení pravidelných schůzek.",
            "Zmenšuje riziko, že zapomeneš zaznamenat termíny nebo odpovědné osoby."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/apply-a-onenote-template-to-a-page" }
        ]
    },
    m_onenote_8: {
        title: "Propojení OneNote s Outlookem",
        description: "OneNote dokáže načíst detaily schůzky z kalendáře Outlooku a rychle vytvořit zápis i sdílet ho s účastníky.",
        benefits: [
            "Nemusíš ručně přepisovat název schůzky, datum ani seznam účastníků.",
            "Úkoly a poznámky snadno propojíš s e-maily i kalendářem.",
            "Zrychluje následné rozeslání shrnutí po skončení porady."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/onenote/onenote-help-and-learning/create-outlook-tasks-in-onenote" }
        ]
    },
    m_onenote_9: {
        title: "Propojení OneNote s Teams a Copilotem",
        description: "Kombinace sdíleného OneNote v kanálu Teams a Copilota dovoluje zápisy jednoduše spravovat, shrnovat a rozvíjet.",
        benefits: [
            "Tým má společný poznámkový blok přímo v kanálu, kde denně komunikuje.",
            "Zápisy lze rychle přetavit do srozumitelných shrnutí a seznamů úkolů.",
            "Zjednodušuje udržování týmových znalostí bez duplicitních dokumentů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/teams/apps-service/add-a-onenote-notebook-in-microsoft-teams" }
        ]
    },
    m_onenote_10: {
        title: "Připnutí bloku OneNote do kanálu MS Teams",
        description: "Připnutím poznámkového bloku jako karty v kanálu MS Teams k němu má celý tým přístup jedním kliknutím.",
        benefits: [
            "Nikdo nemusí hledat odkaz na týmový blok v e-mailech nebo na SharePointu.",
            "Podporuje společné vedení dokumentace přímo tam, kde probíhá týmová diskuze.",
            "Usnadňuje orientaci novým členům projektu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft OneNote", url: "https://support.microsoft.com/cs-cz/teams/apps-service/add-a-onenote-notebook-in-microsoft-teams" }
        ]
    },

    // ========================================================================
    // MICROSOFT FORMS (4 úkoly)
    // ========================================================================
    m_forms_0: {
        title: "Vyplňování formulářů a kvízů v Microsoft Forms",
        description: [
            "Microsoft Forms umožňuje rychle vyplnit dotazníky, zpětnou vazbu nebo krátké znalostní kvízy přímo v prohlížeči bez instalace jakékoli aplikace.",
            "Odpovědi se automaticky vyhodnocují a zadavatel má přehledné výsledky v reálném čase."
        ],
        benefits: [
            "Rychlé a přehledné odevzdání odpovědí bez přeposílání vyplněných souborů e-mailem.",
            "Minimální chybovost díky předdefinovaným volbám a kontrolám povinných polí.",
            "Snazší a rychlejší vyhodnocení pro organizátory školení, porad i průzkumů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Forms", url: "https://support.microsoft.com/cs-cz/forms/welcome-to-copilot-in-forms" }
        ]
    },
    m_forms_1: {
        title: "Vytváření otázek v dotazníku Forms",
        description: "V editoru Forms můžeš během pár minut poskládat dotazník z otázek typu volba, text, hodnocení nebo datum.",
        benefits: [
            "Rychlý sběr zpětné vazby, přihlášek nebo průzkumů bez složitého nastavování.",
            "Správně zvolený typ otázky zajistí čistá a snadno vyhodnotitelná data.",
            "Návrh lze ihned otestovat v náhledu pro počítač i mobil."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Forms", url: "https://support.microsoft.com/cs-cz/forms/create-a-quiz-with-microsoft-forms" }
        ]
    },
    m_forms_2: {
        title: "Administrace dotazníku – nastavení pravidel",
        description: "V nastavení Forms určíš, kdo může odpovídat, zda je formulář anonymní, jestli lze odpovědět jen jednou nebo kdy se sběr uzavře.",
        benefits: [
            "Chrání důvěryhodnost průzkumu i osobní údaje respondentů.",
            "Zabraňuje duplicitním odpovědím nebo vyplňování neoprávněnými osobami.",
            "Indikátor průběhu a vlastní děkovná zpráva zlepšují zážitek z vyplňování."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Forms", url: "https://support.microsoft.com/cs-cz/forms/send-a-form-and-collect-responses" }
        ]
    },
    m_forms_3: {
        title: "Automatizace kolem dotazníku – rozesílka, sběr a vyhodnocení",
        description: "Forms dokáže generovat odkazy, QR kódy i automatické grafy výsledků a ve spojení s Excel/Power Automate zautomatizovat další kroky.",
        benefits: [
            "Ušetří hodiny ručního přepisování odpovědí do tabulek.",
            "Výsledky máš okamžitě v přehledných grafech nebo napojené na týmové notifikace.",
            "QR kód usnadňuje sběr odpovědí na živých školeních, akcích i poradách."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Forms", url: "https://support.microsoft.com/cs-cz/forms/send-a-form-and-collect-responses" }
        ]
    },

    // ========================================================================
    // MICROSOFT TO DO (8 úkolů)
    // ========================================================================
    m_todo_0: {
        title: "Vytváření a evidence úkolů v Microsoft To Do",
        description: [
            "Microsoft To Do je přehledný osobní správce úkolů, do kterého si rychle zapíšeš vše, co potřebuješ vyřídit, nastavíš termín a přidáš si připomenutí.",
            "Propojuje se s Outlookem (označené e-maily) i s Microsoft Teams."
        ],
        benefits: [
            "Už se nebudeš muset spoléhat jen na paměť nebo papírové lepíky na monitoru.",
            "Všechny své osobní úkoly máš přehledně na jednom místě v počítači i v mobilu.",
            "Uvolňuje hlavu pro důležitou práci, protože víš, že na nic nezapomeneš."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_1: {
        title: "Nastavení termínu a připomenutí v To Do",
        description: "Každému úkolu můžeš nastavit termín splnění a časové připomenutí, aby tě aplikace v pravou chvíli upozornila.",
        benefits: [
            "Pomáhá dodržovat slíbené termíny bez zbytečného stresu na poslední chvíli.",
            "Úkoly s termínem se automaticky řadí v zobrazení Plánované.",
            "Připomenutí tě vrátí k důležitému kroku přesně ve chvíli, kdy ho máš řešit."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_2: {
        title: "Plánování v pohledu Můj den",
        description: "Můj den je každodenní čistý seznam toho, na co se chceš zaměřit právě dnes.",
        benefits: [
            "Pomáhá soustředit se na realistický počet priorit místo zahlcení celým backlogem.",
            "Každé ráno ti nabídne rychlou revizi toho, co zbývá dotáhnout.",
            "Odškrtávání splněných položek zvyšuje přehled i motivaci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_3: {
        title: "Sdílené seznamy úkolů",
        description: "Vlastní seznam v To Do můžeš snadno nasdílet s kolegy a společně doplňovat i odškrtávat úkoly.",
        benefits: [
            "Skvěle funguje pro jednoduchou koordinaci malé skupiny nebo přípravu akce.",
            "Každý vidí aktuální stav bez posílání e-mailů s dotazem 'už je to hotové?'.",
            "Minimalizuje riziko, že dva lidé udělají stejnou věc dvakrát."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_4: {
        title: "Přidání přílohy k úkolu",
        description: "Přímo k úkolu v To Do lze přiložit potřebný soubor, takže podklady máš po ruce hned při jeho řešení.",
        benefits: [
            "Ušetří čas při hledání souvisejícího dokumentu na disku nebo v poště.",
            "Udržuje kontext úkolu pohromadě i při návratu po několika dnech.",
            "U sdílených seznamů mají podklady hned k dispozici i ostatní kolegové."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_5: {
        title: "Vytvoření úkolu přímo ze zprávy v Teams",
        description: "Zpráva z chatu nebo kanálu v Teams může snadno vzniknout jako úkol s odkazem zpět na původní konverzaci.",
        benefits: [
            "Důležitý požadavek kolegy nezapadne v dlouhém vlákně chatu.",
            "Úkol si udrží přímou vazbu na původní kontext zprávy.",
            "Umožňuje plynule pokračovat v práci a k požadavku se vrátit v naplánovaný čas."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_6: {
        title: "Vytvoření úkolu z e-mailu",
        description: "E-mail označený příznakem v Outlooku se automaticky promění na úkol v seznamu E-mail s příznakem v To Do.",
        benefits: [
            "Doručená pošta nemusí sloužit jako neuspořádaný seznam úkolů.",
            "K úkolu se vždy dostaneš jedním kliknutím zpět na původní e-mail.",
            "Lépe uhlídáš odpovědi i závazky slíbené v e-mailové komunikaci."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },
    m_todo_7: {
        title: "Zvýraznění důležitých úkolů hvězdičkou",
        description: "Označením úkolu hvězdičkou ho zařadíš do speciálního pohledu Důležité, kde se sdružují tvé nejvyšší priority napříč všemi seznamy.",
        benefits: [
            "Okamžitě vidíš klíčové úkoly, aniž bys musel(a) procházet všechny seznamy zvlášť.",
            "Ulehčuje rozhodování, do čeho se pustit jako první.",
            "Pomáhá udržet pozornost na věcech s největším dopadem."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft To Do", url: "https://support.microsoft.com/cs-cz/todo" }
        ]
    },

    // ========================================================================
    // MICROSOFT PLANNER (6 úkolů)
    // ========================================================================
    m_planner_0: {
        title: "Týmové plánování a vytváření úkolů v Planneru",
        description: [
            "Microsoft Planner slouží k přehlednému řízení týmové práce pomocí nástěnek (karet úkolů), kontejnerů, termínů, priorit a přiřazení konkrétním lidem.",
            "Každý člen týmu tak okamžitě vidí, kdo na čem pracuje a v jakém je úkol stavu."
        ],
        benefits: [
            "Jasná odpovědnost za každý úkol a přehledné termíny pro celý tým.",
            "Různá zobrazení (Mřížka, Panel, Časová osa, Kalendář, Grafy) usnadňují sledování pokroku.",
            "Všechny podklady, přílohy i komentáře jsou přímo u úkolu místo hledání v e-mailech."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Planner", url: "https://support.microsoft.com/cs-cz/planner/training/build-your-plan-in-microsoft-planner" }
        ]
    },
    m_planner_1: {
        title: "Připomenutí a hlídání termínů v Planneru",
        description: "Termíny a připomenutí na kartách úkolů v Planneru pomáhají celému týmu zachytit blížící se milníky včas.",
        benefits: [
            "Zmenšuje riziko zpožděných výstupů a nepříjemných překvapení před poradou.",
            "V pohledu Kalendář a Grafy okamžitě vidíš rozložení práce v čase.",
            "Členové týmu mají jasný přehled o prioritách na následující dny."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Planner", url: "https://support.microsoft.com/cs-cz/outlook/training/set-categories-flags-or-reminders" }
        ]
    },
    m_planner_2: {
        title: "Opakované úkoly v Planneru",
        description: "Nastavením opakování (denně, týdně, měsíčně, ročně) se pravidelné činnosti po dokončení automaticky vygenerují pro další období.",
        benefits: [
            "Už nemusíš každý měsíc ručně vytvářet stejné karty pro reporty nebo kontroly.",
            "Snižuje šanci, že tým na rutinní, ale důležitou povinnost zapomene.",
            "Udržuje jednotnou strukturu opakujících se procesů."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Planner", url: "https://support.microsoft.com/cs-cz/planner/recurring-tasks-in-planner" }
        ]
    },
    m_planner_3: {
        title: "Sdílení týmového plánu",
        description: "Sdílení plánu zpřístupní projektovou nástěnku kolegům, kteří se na něm podílejí nebo potřebují sledovat stav.",
        benefits: [
            "Všichni mají přístup k jednomu aktuálnímu zdroji pravdy o stavu projektu.",
            "Omezuje zdlouhavé posílání stavových tabulek a e-mailových souhrnů.",
            "Podporuje transparentnost a snazší spolupráci mezi členy týmu."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Planner", url: "https://support.microsoft.com/cs-cz/planner" }
        ]
    },
    m_planner_4: {
        title: "Připojení přílohy k úkolu v Planneru",
        description: "Ke každé kartě úkolu v Planneru můžeš připojit soubor nebo odkaz přímo z cloudu, takže podklady jsou vždy na dosah.",
        benefits: [
            "Řešitel úkolu nemusí dohledávat správnou verzi dokumentu v e-mailu ani v chatu.",
            "Veškeré výstupy i zadání zůstávají navázané na historii konkrétního úkolu.",
            "Urychluje předávání práce mezi kolegy."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Planner", url: "https://support.microsoft.com/cs-cz/planner/attach-files-photos-or-links-to-a-task" }
        ]
    },
    m_planner_5: {
        title: "Vytvoření úkolu v Planneru ze zprávy v Teams",
        description: "Požadavek ze zprávy v Microsoft Teams lze rovnou převést na týmovou kartu v Planneru s termínem i přiřazenou osobou.",
        benefits: [
            "Žádný týmový úkol nezapadne v dlouhé konverzaci v kanálu.",
            "Okamžitě má jasného vlastníka, termín i sledování stavu.",
            "Propojuje běžnou komunikaci v Teams se skutečným řízením práce."
        ],
        videos: [],
        links: [
            { title: "Oficiální návod k Microsoft Planner", url: "https://support.microsoft.com/cs-cz/teams/platform/create-a-task-from-a-teams-message" }
        ]
    }
};
