import { ManagedIdentityCredential } from "@azure/identity";
import config from "../config";

/**
 * Call Microsoft Graph API with app-only authentication.
 * Uses ManagedIdentityCredential in Azure, or client secret locally.
 */
export async function callGraphApi(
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
