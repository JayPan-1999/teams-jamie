import { ChatPrompt } from "@microsoft/teams.ai";
import { callGraphApi } from "../graphClient";
import {
    findSiteByAlias,
    findListByAlias,
    getAllSiteAliases,
} from "../sharepointConfig";

// ─── Helper: cap items returned to avoid flooding the prompt ────────
const MAX_LIST_ITEMS = 50;

// ─── Register all SharePoint-related AI functions ───────────────────

export function registerSharePointFunctions(prompt: ChatPrompt): void {
    // ── 1. Search SharePoint sites ──────────────────────────────────
    prompt.function(
        "searchSharePointSites",
        "Search for SharePoint sites by keyword. Also checks the pre-configured alias map. Call this when a user wants to find or browse a SharePoint site.",
        {
            type: "object",
            properties: {
                keyword: {
                    type: "string",
                    description:
                        "The keyword or alias to search for (e.g. 'HR', 'Marketing', '项目管理').",
                },
            },
            required: ["keyword"],
        },
        async (args: { keyword: string }) => {
            const results: any[] = [];

            // 1a. Check alias map first
            const aliasMatch = findSiteByAlias(args.keyword);
            if (aliasMatch) {
                results.push({
                    source: "alias",
                    siteId: aliasMatch.siteId,
                    displayName: aliasMatch.displayName,
                    lists: aliasMatch.lists?.map((l) => ({
                        listId: l.listId,
                        displayName: l.displayName,
                    })),
                });
            }

            // 1b. Also search via Graph API for broader results
            try {
                const searchResult = await callGraphApi(
                    "GET",
                    `/sites?search=${encodeURIComponent(args.keyword)}&$top=10`,
                );
                const sites = searchResult.value || [];
                for (const site of sites) {
                    results.push({
                        source: "graph",
                        siteId: site.id,
                        displayName: site.displayName,
                        webUrl: site.webUrl,
                        description: site.description || "",
                    });
                }
            } catch (err: any) {
                console.error("Graph search sites error:", err?.message);
                if (results.length === 0) {
                    return {
                        success: false,
                        error: `Failed to search sites: ${err?.message}. Make sure the app has Sites.Read.All permission.`,
                    };
                }
            }

            // 1c. Append known aliases for reference
            const knownAliases = getAllSiteAliases();

            return {
                success: true,
                results,
                knownAliases:
                    knownAliases.length > 0 ? knownAliases : undefined,
            };
        },
    );

    // ── 2. Get lists inside a SharePoint site ───────────────────────
    prompt.function(
        "getSharePointLists",
        "Get the available lists and document libraries inside a SharePoint site. Call this after you know the site ID to discover which lists are available.",
        {
            type: "object",
            properties: {
                siteId: {
                    type: "string",
                    description: "The SharePoint site ID from Graph API.",
                },
                siteAlias: {
                    type: "string",
                    description:
                        "Optional: a site alias to look up from the config map. If provided, siteId is ignored.",
                },
            },
            required: [],
        },
        async (args: { siteId?: string; siteAlias?: string }) => {
            let resolvedSiteId = args.siteId;

            // Resolve from alias if provided
            if (args.siteAlias) {
                const aliasConfig = findSiteByAlias(args.siteAlias);
                if (aliasConfig) {
                    resolvedSiteId = aliasConfig.siteId;
                    // If the alias has pre-configured lists, return them directly
                    if (aliasConfig.lists && aliasConfig.lists.length > 0) {
                        return {
                            success: true,
                            siteId: resolvedSiteId,
                            source: "alias-config",
                            lists: aliasConfig.lists.map((l) => ({
                                listId: l.listId,
                                displayName: l.displayName,
                            })),
                        };
                    }
                }
            }

            if (!resolvedSiteId) {
                return {
                    success: false,
                    error: "No siteId or valid siteAlias provided. Please search for a site first using searchSharePointSites.",
                };
            }

            try {
                const result = await callGraphApi(
                    "GET",
                    `/sites/${resolvedSiteId}/lists?$top=30&$select=id,displayName,description,list`,
                );
                const lists = (result.value || []).map((l: any) => ({
                    listId: l.id,
                    displayName: l.displayName,
                    description: l.description || "",
                    template: l.list?.template || "",
                    hidden: l.list?.hidden || false,
                }));

                // Filter out hidden system lists
                const visibleLists = lists.filter((l: any) => !l.hidden);

                return {
                    success: true,
                    siteId: resolvedSiteId,
                    lists: visibleLists,
                };
            } catch (err: any) {
                console.error("Graph get lists error:", err?.message);
                return {
                    success: false,
                    error: `Failed to get lists: ${err?.message}. Make sure the app has Sites.Read.All permission.`,
                };
            }
        },
    );

    // ── 3. Read items from a SharePoint list ────────────────────────
    prompt.function(
        "readSharePointList",
        "Read items from a SharePoint list. Returns the list items with their field values. Call this when a user wants to view or query data from a specific SharePoint list.",
        {
            type: "object",
            properties: {
                siteId: {
                    type: "string",
                    description: "The SharePoint site ID.",
                },
                listId: {
                    type: "string",
                    description: "The SharePoint list ID.",
                },
                siteAlias: {
                    type: "string",
                    description:
                        "Optional: site alias from config map. If provided with listAlias, siteId and listId are ignored.",
                },
                listAlias: {
                    type: "string",
                    description:
                        "Optional: list alias from config map. Used together with siteAlias.",
                },
                filter: {
                    type: "string",
                    description:
                        "Optional: OData $filter expression to filter items, e.g. \"fields/Status eq 'Active'\".",
                },
                top: {
                    type: "number",
                    description: `Optional: max number of items to return. Default and max is ${MAX_LIST_ITEMS}.`,
                },
                select: {
                    type: "string",
                    description:
                        "Optional: comma-separated field names to return, e.g. 'Title,Status,AssignedTo'. If omitted, all fields are returned.",
                },
            },
            required: [],
        },
        async (args: {
            siteId?: string;
            listId?: string;
            siteAlias?: string;
            listAlias?: string;
            filter?: string;
            top?: number;
            select?: string;
        }) => {
            let resolvedSiteId = args.siteId;
            let resolvedListId = args.listId;

            // Resolve from aliases
            if (args.siteAlias) {
                const siteCfg = findSiteByAlias(args.siteAlias);
                if (siteCfg) {
                    resolvedSiteId = siteCfg.siteId;
                    if (args.listAlias) {
                        const listCfg = findListByAlias(
                            siteCfg,
                            args.listAlias,
                        );
                        if (listCfg) {
                            resolvedListId = listCfg.listId;
                        }
                    }
                }
            }

            if (!resolvedSiteId || !resolvedListId) {
                return {
                    success: false,
                    error: "Both siteId and listId are required. Use searchSharePointSites and getSharePointLists to find them first.",
                };
            }

            const top = Math.min(args.top || MAX_LIST_ITEMS, MAX_LIST_ITEMS);

            // Build query string
            let queryParts = [`$top=${top}`, "$expand=fields"];
            if (args.filter) {
                queryParts.push(`$filter=${encodeURIComponent(args.filter)}`);
            }
            if (args.select) {
                // Select specific fields inside the fields object
                const fieldSelect = args.select
                    .split(",")
                    .map((f) => `fields/${f.trim()}`)
                    .join(",");
                queryParts.push(`$select=id,${fieldSelect}`);
            }

            const queryString = queryParts.join("&");
            const endpoint = `/sites/${resolvedSiteId}/lists/${resolvedListId}/items?${queryString}`;

            console.log(`Reading SharePoint list: ${endpoint}`);

            try {
                const result = await callGraphApi("GET", endpoint);
                const items = (result.value || []).map((item: any) => ({
                    id: item.id,
                    fields: item.fields || {},
                }));

                return {
                    success: true,
                    siteId: resolvedSiteId,
                    listId: resolvedListId,
                    itemCount: items.length,
                    items,
                };
            } catch (err: any) {
                console.error("Graph read list items error:", err?.message);
                return {
                    success: false,
                    error: `Failed to read list items: ${err?.message}. Make sure the app has Sites.Read.All permission.`,
                };
            }
        },
    );
}
