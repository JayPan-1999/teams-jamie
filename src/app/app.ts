import { App } from "@microsoft/teams.apps";
import { ChatPrompt } from "@microsoft/teams.ai";
import { LocalStorage } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import {
    Attachment,
    MessageActivity,
    TokenCredentials,
} from "@microsoft/teams.api";
import { ManagedIdentityCredential } from "@azure/identity";
import * as fs from "fs";
import * as path from "path";
import { PDFParse } from "pdf-parse";
import * as mammoth from "mammoth";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import config from "../config";

// Create storage for conversation history
const storage = new LocalStorage();

// Load instructions from file on initialization
function loadInstructions(): string {
    const instructionsFilePath = path.join(__dirname, "instructions.txt");
    return fs.readFileSync(instructionsFilePath, "utf-8").trim();
}

// Load instructions once at startup
const instructions = loadInstructions();

const createTokenFactory = () => {
    return async (
        scope: string | string[],
        tenantId?: string,
    ): Promise<string> => {
        const managedIdentityCredential = new ManagedIdentityCredential({
            clientId: process.env.CLIENT_ID,
        });
        const scopes = Array.isArray(scope) ? scope : [scope];
        const tokenResponse = await managedIdentityCredential.getToken(scopes, {
            tenantId: tenantId,
        });

        return tokenResponse.token;
    };
};

// Configure authentication using TokenCredentials
const tokenCredentials: TokenCredentials = {
    clientId: process.env.CLIENT_ID || "",
    token: createTokenFactory(),
};

const credentialOptions =
    config.MicrosoftAppType === "UserAssignedMsi"
        ? { ...tokenCredentials }
        : undefined;

// Create the app with storage
const app = new App({
    ...credentialOptions,
    storage,
});

// Text-readable file extensions
const TEXT_EXTENSIONS = new Set([
    ".txt",
    ".csv",
    ".json",
    ".xml",
    ".md",
    ".log",
    ".yaml",
    ".yml",
    ".html",
    ".htm",
    ".css",
    ".js",
    ".ts",
    ".jsx",
    ".tsx",
    ".py",
    ".java",
    ".c",
    ".cpp",
    ".h",
    ".hpp",
    ".cs",
    ".go",
    ".rs",
    ".rb",
    ".php",
    ".sql",
    ".sh",
    ".bat",
    ".ps1",
    ".env",
    ".config",
    ".ini",
    ".toml",
    ".cfg",
    ".svg",
]);

// Max file content size (characters) to include in the prompt
const MAX_FILE_CHARS = 100_000;

/**
 * Download a file from a URL and return the raw Buffer.
 * For SharePoint/OneDrive pre-authenticated URLs, uses plain fetch.
 * For Bot Framework blob URLs, uses the authenticated API client.
 */
async function downloadFile(url: string, apiClient?: any): Promise<Buffer> {
    const isSharePointUrl =
        url.includes(".sharepoint.com") || url.includes("1drv.ms");

    // Pre-authenticated SharePoint/OneDrive URLs: use plain fetch first
    if (isSharePointUrl) {
        try {
            const res = await fetch(url);
            if (res.ok) {
                const arrayBuf = await res.arrayBuffer();
                console.log(
                    `  ✅ Downloaded via plain fetch (${arrayBuf.byteLength} bytes)`,
                );
                return Buffer.from(arrayBuf);
            }
            console.warn(
                `  ⚠️ Plain fetch returned HTTP ${res.status}, trying authenticated download...`,
            );
        } catch (err: any) {
            console.warn(
                `  ⚠️ Plain fetch failed (${err?.message}), trying authenticated download...`,
            );
        }
    }

    // Bot Framework API client (for blob URLs or as fallback)
    if (apiClient?.http) {
        try {
            const response = await apiClient.http.get(url, {
                responseType: "arraybuffer",
            });
            console.log(
                `  ✅ Downloaded via authenticated API client (${response.data?.byteLength ?? 0} bytes)`,
            );
            return Buffer.from(response.data);
        } catch (err: any) {
            console.warn(
                `  ⚠️ Authenticated download failed (${err?.message})`,
            );
            // If we already tried plain fetch for SharePoint, don't retry
            if (isSharePointUrl) {
                throw new Error(
                    `Failed to download file from SharePoint: both plain and authenticated requests failed`,
                );
            }
        }
    }

    // Final fallback: plain fetch (for non-SharePoint URLs not yet tried)
    const res = await fetch(url);
    if (!res.ok) {
        throw new Error(
            `Download failed: HTTP ${res.status} ${res.statusText}`,
        );
    }
    const arrayBuf = await res.arrayBuffer();
    console.log(
        `  ✅ Downloaded via plain fetch fallback (${arrayBuf.byteLength} bytes)`,
    );
    return Buffer.from(arrayBuf);
}

/**
 * Extract text from a PDF buffer using pdf-parse.
 */
async function extractPdfText(buffer: Buffer): Promise<string> {
    const parser = new PDFParse({ data: new Uint8Array(buffer) });
    try {
        const result = await parser.getText();
        return result.text;
    } finally {
        await parser.destroy();
    }
}

/**
 * Extract text from a DOCX buffer using mammoth.
 */
async function extractDocxText(buffer: Buffer): Promise<string> {
    const result = await mammoth.extractRawText({ buffer });
    return result.value;
}

/**
 * Extract text from a PPTX buffer by reading slide XML from the ZIP.
 */
async function extractPptxText(buffer: Buffer): Promise<string> {
    const zip = await JSZip.loadAsync(buffer);
    const slideTexts: string[] = [];

    // Collect slide file names and sort them numerically
    const slideFiles = Object.keys(zip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)?.[1] || "0");
            const numB = parseInt(b.match(/slide(\d+)/)?.[1] || "0");
            return numA - numB;
        });

    for (const slideFile of slideFiles) {
        const xml = await zip.files[slideFile].async("text");
        // Extract text content from XML tags like <a:t>...</a:t>
        const texts = xml
            .match(/<a:t[^>]*>([^<]*)<\/a:t>/g)
            ?.map((tag) => tag.replace(/<[^>]+>/g, ""))
            .filter((t) => t.trim().length > 0);
        if (texts && texts.length > 0) {
            const slideNum = slideFile.match(/slide(\d+)/)?.[1] || "?";
            slideTexts.push(`[Slide ${slideNum}]\n${texts.join(" ")}`);
        }
    }

    return slideTexts.join("\n\n");
}

/**
 * Extract text from an XLSX/XLS buffer using xlsx.
 */
function extractXlsxText(buffer: Buffer): string {
    const workbook = XLSX.read(buffer, { type: "buffer" });
    const sheetTexts: string[] = [];

    for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        const csv = XLSX.utils.sheet_to_csv(sheet);
        if (csv.trim().length > 0) {
            sheetTexts.push(`[Sheet: ${sheetName}]\n${csv}`);
        }
    }

    return sheetTexts.join("\n\n");
}

/**
 * Determine the download URL from a Teams attachment.
 */
function getDownloadUrl(attachment: Attachment): string | undefined {
    if (
        attachment.contentType ===
        "application/vnd.microsoft.teams.file.download.info"
    ) {
        return attachment.content?.downloadUrl ?? attachment.contentUrl;
    }
    return attachment.contentUrl;
}

/**
 * Determine if a file is text-readable based on extension or content type.
 */
function isTextFile(fileName: string, contentType?: string): boolean {
    const ext = path.extname(fileName).toLowerCase();
    return (
        TEXT_EXTENSIONS.has(ext) ||
        (contentType?.startsWith("text/") ?? false) ||
        contentType === "application/json"
    );
}

/**
 * Download and extract text content from message attachments.
 * Supports: plain text files, PDF, and common code files.
 * Binary/image files are noted but content is not extracted.
 */
async function processAttachments(
    attachments?: Attachment[],
    apiClient?: any,
): Promise<string> {
    if (!attachments || attachments.length === 0) return "";

    const parts: string[] = [];

    for (const attachment of attachments) {
        const fileName = attachment.name || "unknown";
        const ext = path.extname(fileName).toLowerCase();

        try {
            const downloadUrl = getDownloadUrl(attachment);

            if (!downloadUrl) {
                // Inline content (e.g. adaptive cards) – skip
                continue;
            }

            console.log(
                `Processing attachment: "${fileName}", contentType: ${attachment.contentType}, url: ${downloadUrl.substring(0, 100)}...`,
            );

            // --- PDF files ---
            if (
                ext === ".pdf" ||
                attachment.contentType === "application/pdf"
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = await extractPdfText(buffer);
                if (text.trim().length === 0) {
                    parts.push(
                        `📄 [File: ${fileName} – PDF has no extractable text (may be scanned/image-based)]`,
                    );
                } else if (text.length > MAX_FILE_CHARS) {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated, total ${text.length} chars)\n[End of file: ${fileName}]`,
                    );
                } else {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`,
                    );
                }
                continue;
            }

            // --- DOCX files ---
            if (
                ext === ".docx" ||
                attachment.contentType ===
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = await extractDocxText(buffer);
                if (text.trim().length === 0) {
                    parts.push(
                        `📄 [File: ${fileName} – DOCX has no extractable text]`,
                    );
                } else if (text.length > MAX_FILE_CHARS) {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated, total ${text.length} chars)\n[End of file: ${fileName}]`,
                    );
                } else {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`,
                    );
                }
                continue;
            }

            // --- PPTX files ---
            if (
                ext === ".pptx" ||
                attachment.contentType ===
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = await extractPptxText(buffer);
                if (text.trim().length === 0) {
                    parts.push(
                        `📄 [File: ${fileName} – PPTX has no extractable text]`,
                    );
                } else if (text.length > MAX_FILE_CHARS) {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated, total ${text.length} chars)\n[End of file: ${fileName}]`,
                    );
                } else {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`,
                    );
                }
                continue;
            }

            // --- XLSX / XLS files ---
            if (
                [".xlsx", ".xls"].includes(ext) ||
                attachment.contentType?.includes("spreadsheet")
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = extractXlsxText(buffer);
                if (text.trim().length === 0) {
                    parts.push(
                        `📄 [File: ${fileName} – spreadsheet has no extractable text]`,
                    );
                } else if (text.length > MAX_FILE_CHARS) {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated, total ${text.length} chars)\n[End of file: ${fileName}]`,
                    );
                } else {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`,
                    );
                }
                continue;
            }

            // --- Text / code files ---
            if (isTextFile(fileName, attachment.contentType)) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = buffer.toString("utf-8");
                if (text.length > MAX_FILE_CHARS) {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated, total ${text.length} chars)\n[End of file: ${fileName}]`,
                    );
                } else {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`,
                    );
                }
                continue;
            }

            // --- Images ---
            if (attachment.contentType?.startsWith("image/")) {
                parts.push(
                    `🖼️ [Image uploaded: ${fileName} – image content analysis is not supported yet]`,
                );
                continue;
            }

            // --- Other files – try to read as UTF-8 ---
            try {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = new TextDecoder("utf-8", { fatal: true }).decode(
                    buffer,
                );
                if (text.length <= MAX_FILE_CHARS) {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`,
                    );
                } else {
                    parts.push(
                        `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated)\n[End of file: ${fileName}]`,
                    );
                }
            } catch {
                parts.push(
                    `📎 [File: ${fileName} (${attachment.contentType || "unknown type"}) – binary file, content extraction not supported]`,
                );
            }
        } catch (err) {
            console.error(`Error processing attachment "${fileName}":`, err);
            parts.push(`⚠️ [Error processing file: ${fileName}]`);
        }
    }

    return parts.join("\n\n");
}

/**
 * Call Microsoft Graph API with app-only authentication.
 * Uses ManagedIdentityCredential in Azure, or client secret locally.
 */
async function callGraphApi(
    method: "GET" | "POST" | "PATCH" | "DELETE",
    endpoint: string,
    body?: any,
): Promise<any> {
    let token: string;

    if (config.MicrosoftAppType === "UserAssignedMsi") {
        const credential = new ManagedIdentityCredential({
            clientId: process.env.CLIENT_ID,
        });
        const tokenResponse = await credential.getToken(
            "https://graph.microsoft.com/.default",
        );
        token = tokenResponse.token;
    } else {
        // For local dev: use client credentials flow
        const tokenUrl = `https://login.microsoftonline.com/${config.MicrosoftAppTenantId}/oauth2/v2.0/token`;
        const params = new URLSearchParams({
            client_id: config.MicrosoftAppId || "",
            client_secret: config.MicrosoftAppPassword || "",
            scope: "https://graph.microsoft.com/.default",
            grant_type: "client_credentials",
        });
        const tokenRes = await fetch(tokenUrl, {
            method: "POST",
            body: params,
        });
        if (!tokenRes.ok) {
            throw new Error(`Token request failed: HTTP ${tokenRes.status}`);
        }
        const tokenData = (await tokenRes.json()) as any;
        token = tokenData.access_token;
    }

    const url = endpoint.startsWith("http")
        ? endpoint
        : `https://graph.microsoft.com/v1.0${endpoint}`;
    const res = await fetch(url, {
        method,
        headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
        },
        body: body ? JSON.stringify(body) : undefined,
    });

    if (!res.ok) {
        const errorBody = await res.text();
        throw new Error(
            `Graph API ${method} ${endpoint} failed: HTTP ${res.status} - ${errorBody}`,
        );
    }

    return res.json();
}

// Handle incoming messages
app.on("message", async ({ send, stream, activity, api, appGraph }) => {
    //Get conversation history
    const conversationKey = `${activity.conversation.id}/${activity.from.id}`;
    const messages = storage.get(conversationKey) || [];

    try {
        // Process any file attachments (pass api client for authenticated downloads)
        const attachmentContent = await processAttachments(
            activity.attachments,
            api,
        );

        // Build the full message text, appending attachment content when present
        let messageText = activity.text || "";
        if (attachmentContent) {
            messageText = messageText
                ? `${messageText}\n\n---\nUploaded files:\n${attachmentContent}`
                : `The user uploaded the following files:\n${attachmentContent}`;
        }

        // Inject current time context so the AI can resolve relative dates like "tomorrow 3pm"
        const now = new Date();
        const timeContext = `[Current date/time: ${now.toISOString()}, timezone offset: UTC${now.getTimezoneOffset() <= 0 ? "+" : "-"}${Math.abs(now.getTimezoneOffset() / 60)}]`;

        // Resolve the current user's identity (email/UPN) from AAD Object ID
        let userContext = "";
        try {
            const aadObjectId = activity.from.aadObjectId;
            const userName = activity.from.name || "";
            console.log(
                `  🔍 User info - id: ${activity.from.id}, aadObjectId: ${aadObjectId}, name: ${userName}`,
            );
            if (aadObjectId) {
                const graphUser = await callGraphApi(
                    "GET",
                    `/users/${aadObjectId}`,
                );
                const userEmail =
                    graphUser.mail || graphUser.userPrincipalName || "";
                if (userEmail) {
                    userContext = `[Current user: ${userName}, email: ${userEmail}]`;
                    console.log(
                        `  ✅ Resolved current user: ${userName} <${userEmail}>`,
                    );
                }
            } else {
                console.warn(`  ⚠️ No aadObjectId available on activity.from`);
            }
        } catch (err: any) {
            console.warn(
                `  ⚠️ Could not resolve current user email: ${err?.message}`,
            );
        }

        messageText = messageText
            ? `${timeContext}\n${userContext ? userContext + "\n" : ""}${messageText}`
            : "";

        if (!messageText) {
            await send("Please send a message or upload a supported file.");
            return;
        }

        const prompt = new ChatPrompt({
            messages,
            instructions,
            model: new OpenAIChatModel({
                model: config.azureOpenAIDeploymentName,
                apiKey: config.azureOpenAIKey,
                endpoint: config.azureOpenAIEndpoint,
                apiVersion: "2024-10-21",
            }),
        });

        // Register the createMeeting function for AI function calling
        prompt.function(
            "createMeeting",
            "Create a Microsoft Teams online meeting. Call this when a user wants to schedule or create a meeting.",
            {
                type: "object",
                properties: {
                    subject: {
                        type: "string",
                        description: "The subject/title of the meeting",
                    },
                    startTime: {
                        type: "string",
                        description:
                            "The meeting start time in ISO 8601 format, e.g. 2025-03-01T15:00:00",
                    },
                    durationMinutes: {
                        type: "number",
                        description:
                            "Duration of the meeting in minutes. Default is 30.",
                    },
                    attendees: {
                        type: "array",
                        items: { type: "string" },
                        description: "Array of attendee email addresses",
                    },
                },
                required: ["subject", "startTime", "attendees"],
            },
            async (args: {
                subject: string;
                startTime: string;
                durationMinutes?: number;
                attendees: string[];
            }) => {
                const duration = args.durationMinutes || 30;
                const startDate = new Date(args.startTime);
                const endDate = new Date(
                    startDate.getTime() + duration * 60 * 1000,
                );

                // Build the Graph API request body for creating an online meeting event
                const eventBody = {
                    subject: args.subject,
                    start: {
                        dateTime: startDate.toISOString(),
                        timeZone: "UTC",
                    },
                    end: {
                        dateTime: endDate.toISOString(),
                        timeZone: "UTC",
                    },
                    attendees: args.attendees.map((email) => ({
                        emailAddress: { address: email },
                        type: "required",
                    })),
                    isOnlineMeeting: true,
                    onlineMeetingProvider: "teamsForBusiness",
                };

                console.log(
                    "Creating meeting via Graph API:",
                    JSON.stringify(eventBody, null, 2),
                );

                try {
                    // Use the first attendee as the organizer
                    const organizer = args.attendees[0];
                    const event = await callGraphApi(
                        "POST",
                        `/users/${organizer}/events`,
                        eventBody,
                    );

                    console.log("Meeting created successfully:", event.id);

                    return {
                        success: true,
                        meetingId: event.id,
                        subject: event.subject,
                        startTime: event.start?.dateTime,
                        endTime: event.end?.dateTime,
                        joinUrl: event.onlineMeeting?.joinUrl || event.webLink,
                        organizer: organizer,
                        attendees: args.attendees,
                    };
                } catch (graphError: any) {
                    console.error(
                        "Graph API error creating meeting:",
                        graphError?.response?.data || graphError?.message,
                    );

                    // Fallback: try /users/{user}/onlineMeetings (simpler endpoint)
                    try {
                        const onlineMeetingBody = {
                            subject: args.subject,
                            startDateTime: startDate.toISOString(),
                            endDateTime: endDate.toISOString(),
                            participants: {
                                attendees: args.attendees.map((email) => ({
                                    upn: email,
                                    role: "attendee",
                                })),
                            },
                        };

                        const meeting = await callGraphApi(
                            "POST",
                            `/users/${args.attendees[0]}/onlineMeetings`,
                            onlineMeetingBody,
                        );
                        console.log(
                            "Online meeting created successfully:",
                            meeting.id,
                        );

                        return {
                            success: true,
                            meetingId: meeting.id,
                            subject: meeting.subject,
                            startTime: meeting.startDateTime,
                            endTime: meeting.endDateTime,
                            joinUrl: meeting.joinWebUrl,
                            attendees: args.attendees,
                        };
                    } catch (fallbackError: any) {
                        console.error(
                            "Fallback Graph API error:",
                            fallbackError?.response?.data ||
                                fallbackError?.message,
                        );
                        return {
                            success: false,
                            error: `Failed to create meeting: ${graphError?.response?.data?.error?.message || graphError?.message || "Unknown error"}. Please ensure the app has Calendars.ReadWrite or OnlineMeetings.ReadWrite.All permission in Azure AD.`,
                        };
                    }
                }
            },
        );

        // Register the createGroupChat function for AI function calling
        prompt.function(
            "createGroupChat",
            "Create a Microsoft Teams group chat with specified members. Call this when a user wants to create a group chat or group conversation.",
            {
                type: "object",
                properties: {
                    topic: {
                        type: "string",
                        description:
                            "The display name / topic of the group chat. Optional but recommended.",
                    },
                    members: {
                        type: "array",
                        items: { type: "string" },
                        description:
                            "Array of member email addresses (UPNs) to add to the group chat. At least 2 members required.",
                    },
                },
                required: ["members"],
            },
            async (args: { topic?: string; members: string[] }) => {
                if (!args.members || args.members.length < 2) {
                    return {
                        success: false,
                        error: "At least 2 member email addresses are required to create a group chat.",
                    };
                }

                // Build the members array – all members get "owner" role so they can manage the chat
                const membersPayload = args.members.map((email) => ({
                    "@odata.type": "#microsoft.graph.aadUserConversationMember",
                    roles: ["owner"],
                    "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${email}')`,
                }));

                const chatBody: any = {
                    chatType: "group",
                    members: membersPayload,
                };

                if (args.topic) {
                    chatBody.topic = args.topic;
                }

                console.log(
                    "Creating group chat via Graph API:",
                    JSON.stringify(chatBody, null, 2),
                );

                try {
                    const chat = await callGraphApi("POST", "/chats", chatBody);

                    console.log("Group chat created successfully:", chat.id);

                    const chatLink = `https://teams.microsoft.com/l/chat/${encodeURIComponent(chat.id)}/0`;

                    return {
                        success: true,
                        chatId: chat.id,
                        topic: chat.topic || args.topic || "(no topic)",
                        chatType: chat.chatType,
                        webUrl: chat.webUrl || chatLink,
                        members: args.members,
                    };
                } catch (err: any) {
                    console.error(
                        "Graph API error creating group chat:",
                        err?.message,
                    );
                    return {
                        success: false,
                        error: `Failed to create group chat: ${err?.message || "Unknown error"}. Please ensure the app has Chat.Create permission in Azure AD.`,
                    };
                }
            },
        );

        if (activity.conversation.isGroup) {
            // If the conversation is a group chat, we need to send the final response
            // back to the group chat
            const response = await prompt.send(messageText);
            const responseActivity = new MessageActivity(response.content)
                .addAiGenerated()
                .addFeedback();
            await send(responseActivity);
        } else {
            await prompt.send(messageText, {
                onChunk: (chunk) => {
                    stream.emit(chunk);
                },
            });
            // We wrap the final response with an AI Generated indicator
            stream.emit(new MessageActivity().addAiGenerated().addFeedback());
        }
        storage.set(conversationKey, messages);
    } catch (error) {
        console.error(error);
        await send("The agent encountered an error or bug.");
        await send(
            "To continue to run this agent, please fix the agent source code.",
        );
    }
});

app.on("message.submit.feedback", async ({ activity }) => {
    //add custom feedback process logic here
    console.log("Your feedback is " + JSON.stringify(activity.value));
});

// Handle file consent – user accepted the file upload
app.on("file.consent.accept" as any, async ({ activity, send }: any) => {
    console.log("File consent accepted:", JSON.stringify(activity.value));
    // Acknowledge the consent – Teams will proceed with the upload
    return { status: 200, body: {} };
});

// Handle file consent – user declined the file upload
app.on("file.consent.decline" as any, async ({ activity, send }: any) => {
    console.log("File consent declined:", JSON.stringify(activity.value));
    await send("File upload was cancelled.");
    return { status: 200, body: {} };
});

export default app;
