// ----------------------------------------------------------------------------
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
// ----------------------------------------------------------------------------

/**
 * Proxy function to handle Power BI Export API calls.
 *
 * Vercel Serverless Function signature:
 * export default async function handler(request, response)
 */
export default async function handler(request, response) {
    const { method, query, body } = request;
    const action = query.action;

    // Authorization header (Bearer token)
    const authHeader = request.headers.authorization;

    if (!authHeader) {
        return response.status(401).json({ error: "Unauthorized: Missing access token" });
    }

    const accessToken = authHeader.replace("Bearer ", "");
    const baseUrl = "https://api.powerbi.com/v1.0/myorg/groups/";

    try {
        if (action === "start" && method === "POST") {
            // Start Export
            const { workspaceId, reportId, format } = body;

            if (!workspaceId || !reportId || !format) {
                return response.status(400).json({ error: "Missing required parameters: workspaceId, reportId, format" });
            }

            const url = `${baseUrl}${workspaceId}/reports/${reportId}/ExportTo`;

            const powerBiResponse = await fetch(url, {
                method: "POST",
                headers: {
                    "Authorization": `Bearer ${accessToken}`,
                    "Content-Type": "application/json"
                },
                body: JSON.stringify({ format: format })
            });

            if (!powerBiResponse.ok) {
                const errorData = await powerBiResponse.json();
                return response.status(powerBiResponse.status).json(errorData);
            }

            const data = await powerBiResponse.json();
            return response.status(200).json(data);

        } else if (action === "poll" && method === "GET") {
            // Poll Status
            const { workspaceId, reportId, exportId } = query;

            if (!workspaceId || !reportId || !exportId) {
                return response.status(400).json({ error: "Missing required parameters: workspaceId, reportId, exportId" });
            }

            const url = `${baseUrl}${workspaceId}/reports/${reportId}/exports/${exportId}`;

            const powerBiResponse = await fetch(url, {
                method: "GET",
                headers: {
                    "Authorization": `Bearer ${accessToken}`
                }
            });

            if (!powerBiResponse.ok) {
                const errorData = await powerBiResponse.json();
                return response.status(powerBiResponse.status).json(errorData);
            }

            const data = await powerBiResponse.json();
            return response.status(200).json(data);

        } else {
            return response.status(400).json({ error: "Invalid action or method" });
        }
    } catch (error) {
        console.error("Proxy error:", error);
        return response.status(500).json({ error: "Internal Server Error", details: error.message });
    }
}
