import { ChatPrompt } from "@microsoft/teams.ai";
import { callGraphApi } from "../graphClient";

/**
 * Register the "createGroupChat" function on a ChatPrompt instance.
 * Enables the AI to create Teams group chats via function calling.
 */
export function registerGroupChatFunction(prompt: ChatPrompt): void {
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
}
