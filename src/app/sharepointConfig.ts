/**
 * SharePoint site/list alias configuration.
 *
 * This map lets users reference SharePoint resources by friendly names
 * instead of raw IDs. The AI will look up aliases here first; if no
 * match is found it falls back to dynamic Graph API search.
 *
 * Matching rules (all case-insensitive):
 *   1. Exact alias match       — "jscciportal"
 *   2. Fuzzy match (no spaces) — "JSC CI Portal" → "jscciportal" ✓
 *   3. Keyword match           — "CI Portal" or "Portal" → matches keywords ✓
 *
 * To add a new entry:
 *   1. Find the site-id:  GET https://graph.microsoft.com/v1.0/sites?search={keyword}
 *   2. Find the list-id:  GET https://graph.microsoft.com/v1.0/sites/{site-id}/lists
 *   3. Add a record below.
 */

export interface SharePointSiteConfig {
    /** Human-readable display name */
    displayName: string;
    /** Graph API site ID  (e.g. "contoso.sharepoint.com,guid1,guid2") */
    siteId: string;
    /**
     * Alternative names the user might use to refer to this site.
     * Matching is case-insensitive and spaces are ignored.
     * e.g. ["JSCCIPortal", "JSC CI Portal", "CI Portal", "Portal"]
     */
    aliases: string[];
    /**
     * Extra keywords for partial / substring matching.
     * If the user's input contains any of these keywords, this site is matched.
     * e.g. ["ci", "portal", "jsc"]
     */
    keywords?: string[];
    /** Optional: pre-configured lists inside this site */
    lists?: SharePointListConfig[];
}

export interface SharePointListConfig {
    /** Friendly alias / display name for the list */
    displayName: string;
    /** Graph API list ID */
    listId: string;
    /** Alternative names for fuzzy matching */
    aliases?: string[];
}

// ─── Site configurations ────────────────────────────────────────────

const SITE_CONFIGS: SharePointSiteConfig[] = [
    // ── Example (uncomment & fill in real values) ──
    {
        displayName: "JSCCIPortal",
        siteId: "contoso.sharepoint.com,aaa-bbb,ccc-ddd",
        aliases: ["JSCCIPortal", "JSC CI Portal", "CI Portal", "Portal"],
        keywords: ["ci", "portal", "jsc"],
        // lists: [
        //     {
        //         displayName: "Projects",
        //         listId: "eee-fff",
        //         aliases: ["project", "项目"],
        //     },
        //     {
        //         displayName: "Tasks",
        //         listId: "ggg-hhh",
        //         aliases: ["task", "任务"],
        //     },
        // ],
    },
    // {
    //     displayName: "HR Portal",
    //     siteId: "contoso.sharepoint.com,111-222,333-444",
    //     aliases: ["HR", "HR Portal", "人力资源"],
    //     keywords: ["hr", "人力"],
    //     lists: [
    //         { displayName: "Employees", listId: "555-666", aliases: ["员工", "employee"] },
    //     ],
    // },
];

// ─── Normalize helper ───────────────────────────────────────────────

/** Remove spaces, hyphens, underscores and lowercase for fuzzy comparison */
function normalize(s: string): string {
    return s.toLowerCase().replace(/[\s\-_]/g, "");
}

// ─── Lookup helpers ─────────────────────────────────────────────────

/**
 * Find a site config by user input (case-insensitive, fuzzy, keyword).
 *
 * Match priority:
 *   1. Exact alias match (after normalization)
 *   2. Keyword match (input contains a keyword)
 *
 * Returns undefined if no match.
 */
export function findSiteByAlias(
    input: string,
): SharePointSiteConfig | undefined {
    const normalizedInput = normalize(input);
    const lowerInput = input.toLowerCase().trim();

    // Pass 1: exact / fuzzy alias match
    for (const cfg of SITE_CONFIGS) {
        for (const alias of cfg.aliases) {
            if (normalize(alias) === normalizedInput) {
                return cfg;
            }
        }
    }

    // Pass 2: keyword match (input contains keyword)
    for (const cfg of SITE_CONFIGS) {
        if (cfg.keywords) {
            for (const kw of cfg.keywords) {
                if (lowerInput.includes(kw.toLowerCase())) {
                    return cfg;
                }
            }
        }
    }

    return undefined;
}

/**
 * Find a list config inside a site by list alias (fuzzy).
 */
export function findListByAlias(
    siteConfig: SharePointSiteConfig,
    listAlias: string,
): SharePointListConfig | undefined {
    const normalizedInput = normalize(listAlias);

    return siteConfig.lists?.find((l) => {
        // Match displayName
        if (normalize(l.displayName) === normalizedInput) return true;
        // Match any alias
        if (l.aliases?.some((a) => normalize(a) === normalizedInput))
            return true;
        return false;
    });
}

/**
 * Return all configured sites with their aliases (for the AI to reference).
 */
export function getAllSiteAliases(): {
    displayName: string;
    aliases: string[];
}[] {
    return SITE_CONFIGS.map((cfg) => ({
        displayName: cfg.displayName,
        aliases: cfg.aliases,
    }));
}
