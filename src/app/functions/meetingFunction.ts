import { ChatPrompt } from "@microsoft/teams.ai";
import { callGraphApi } from "../graphClient";

/**
 * Register the "createMeeting" function on a ChatPrompt instance.
 * Enables the AI to create Teams online meetings via function calling.
 */
export function registerMeetingFunction(prompt: ChatPrompt): void {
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
                        fallbackError?.response?.data || fallbackError?.message,
                    );
                    return {
                        success: false,
                        error: `Failed to create meeting: ${graphError?.response?.data?.error?.message || graphError?.message || "Unknown error"}. Please ensure the app has Calendars.ReadWrite or OnlineMeetings.ReadWrite.All permission in Azure AD.`,
                    };
                }
            }
        },
    );
}
