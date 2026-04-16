import { App } from "@microsoft/teams.apps";
import { ChatPrompt } from "@microsoft/teams.ai";
import { LocalStorage } from "@microsoft/teams.common";
import { OpenAIChatModel } from "@microsoft/teams.openai";
import {
    MessageActivity,
    TokenCredentials,
    TypingActivity,
} from "@microsoft/teams.api";
import { ManagedIdentityCredential } from "@azure/identity";
import * as fs from "fs";
import * as path from "path";
import config from "../config";

// Utility modules
import { callGraphApi } from "./graphClient";
import { processAttachments } from "./fileProcessing";
import { registerMeetingFunction } from "./functions/meetingFunction";
import { registerGroupChatFunction } from "./functions/groupChatFunction";
import { registerSharePointFunctions } from "./functions/sharepointFunction";

// --- Initialization ---

const storage = new LocalStorage();
const THINKING_INTERVAL_MS = 2500;

function loadInstructions(): string {
    const instructionsFilePath = path.join(__dirname, "instructions.txt");
    return fs.readFileSync(instructionsFilePath, "utf-8").trim();
}

const instructions = loadInstructions();

function startThinkingIndicator(send: (activity: any) => Promise<any>) {
    let stopped = false;
    let inFlight = false;

    const emitTyping = async () => {
        if (stopped || inFlight) {
            return;
        }

        inFlight = true;
        try {
            await send(new TypingActivity());
        } catch (error: any) {
            console.warn(
                `Failed to send typing activity: ${error?.message || error}`,
            );
        } finally {
            inFlight = false;
        }
    };

    void emitTyping();

    const timer = setInterval(() => {
        void emitTyping();
    }, THINKING_INTERVAL_MS);

    return () => {
        stopped = true;
        clearInterval(timer);
    };
}

// --- Authentication ---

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

const tokenCredentials: TokenCredentials = {
    clientId: process.env.CLIENT_ID || "",
    token: createTokenFactory(),
};

const credentialOptions =
    config.MicrosoftAppType === "UserAssignedMsi"
        ? { ...tokenCredentials }
        : undefined;

// --- App instance ---

const app = new App({
    ...credentialOptions,
    storage,
});

// --- Resolve current user email ---

async function resolveCurrentUserEmail(
    aadObjectId?: string,
    userName?: string,
): Promise<string> {
    if (!aadObjectId) {
        console.warn("  Warning: No aadObjectId available on activity.from");
        return "";
    }

    console.log(
        `  Resolving user - aadObjectId: ${aadObjectId}, name: ${userName}`,
    );

    try {
        const graphUser = await callGraphApi("GET", `/users/${aadObjectId}`);
        const email = graphUser.mail || graphUser.userPrincipalName || "";
        if (email) {
            console.log(`  Resolved current user: ${userName} <${email}>`);
        }
        return email;
    } catch (err: any) {
        console.warn(
            `  Warning: Could not resolve current user email: ${err?.message}`,
        );
        return "";
    }
}

// --- Message handler ---

app.on("message", async ({ send, stream, activity, api }) => {
    const conversationKey = `${activity.conversation.id}/${activity.from.id}`;
    const messages = storage.get(conversationKey) || [];
    let stopThinking = () => {};

    try {
        // 1. Process file attachments
        const attachmentContent = await processAttachments(
            activity.attachments,
            api,
        );

        // 2. Build the message text
        let messageText = activity.text || "";
        if (attachmentContent) {
            messageText = messageText
                ? `${messageText}\n\n---\nUploaded files:\n${attachmentContent}`
                : `The user uploaded the following files:\n${attachmentContent}`;
        }

        // 3. Inject time context
        const now = new Date();
        const timeContext = `[Current date/time: ${now.toISOString()}, timezone offset: UTC${now.getTimezoneOffset() <= 0 ? "+" : "-"}${Math.abs(now.getTimezoneOffset() / 60)}]`;

        // 4. Resolve current user identity
        const userName = activity.from.name || "";
        const userEmail = await resolveCurrentUserEmail(
            activity.from.aadObjectId,
            userName,
        );
        const userContext = userEmail
            ? `[Current user: ${userName}, email: ${userEmail}]`
            : "";

        // 5. Combine context + message
        messageText = messageText
            ? `${timeContext}\n${userContext ? userContext + "\n" : ""}${messageText}`
            : "";

        if (!messageText) {
            await send("Please send a message or upload a supported file.");
            return;
        }

        // 6. Create prompt & register functions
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

        registerMeetingFunction(prompt);
        registerGroupChatFunction(prompt);
        registerSharePointFunctions(prompt);

        stopThinking = startThinkingIndicator(send);

        // 7. Send response
        if (activity.conversation.isGroup) {
            const response = await prompt.send(messageText);
            stopThinking();
            const responseActivity = new MessageActivity(response.content)
                .addAiGenerated()
                .addFeedback();
            await send(responseActivity);
        } else {
            await prompt.send(messageText, {
                onChunk: (chunk) => {
                    stopThinking();
                    stream.emit(chunk);
                },
            });
            stopThinking();
            stream.emit(new MessageActivity().addAiGenerated().addFeedback());
        }

        storage.set(conversationKey, messages);
    } catch (error) {
        stopThinking();
        console.error(error);
        await send("The agent encountered an error or bug.");
        await send(
            "To continue to run this agent, please fix the agent source code.",
        );
    }
});

// --- Feedback handler ---

app.on("message.submit.feedback", async ({ activity }) => {
    console.log("Your feedback is " + JSON.stringify(activity.value));
});

// --- File consent handlers ---

app.on("file.consent.accept" as any, async ({ activity, send }: any) => {
    console.log("File consent accepted:", JSON.stringify(activity.value));
    return { status: 200, body: {} };
});

app.on("file.consent.decline" as any, async ({ activity, send }: any) => {
    console.log("File consent declined:", JSON.stringify(activity.value));
    await send("File upload was cancelled.");
    return { status: 200, body: {} };
});

export default app;
