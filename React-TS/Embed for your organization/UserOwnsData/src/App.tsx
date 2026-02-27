// ----------------------------------------------------------------------------
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
// ----------------------------------------------------------------------------

import React from "react";
import { UserAgentApplication, AuthError, AuthResponse } from "msal";
import { service, factories, models, IEmbedConfiguration } from "powerbi-client";
import "./App.css";
import * as config from "./Config";

const powerbi = new service.Service(factories.hpmFactory, factories.wpmpFactory, factories.routerFactory);

let accessToken = "";
let embedUrl = "";
let reportContainer: HTMLElement;
let reportRef: React.Ref<HTMLDivElement>;
let loading: JSX.Element;

// eslint-disable-next-line @typescript-eslint/no-empty-interface
interface AppProps { };
interface AppState { accessToken: string; embedUrl: string; error: string[]; isExporting: boolean; exportError: string | null };

class App extends React.Component<AppProps, AppState> {

    constructor(props: AppProps) {
        super(props);

        this.state = { accessToken: "", embedUrl: "", error: [], isExporting: false, exportError: null };

        reportRef = React.createRef();

        // Report container
        loading = (
            <div
                id="reportContainer"
                ref={reportRef} >
                Loading the report...
            </div>
        );
    }

    // React function
    render(): JSX.Element {

        let exportButton: JSX.Element | null = null;

        if (this.state.error.length) {

            // Cleaning the report container contents and rendering the error message in multiple lines
            if (reportContainer) {
                reportContainer.textContent = "";
                this.state.error.forEach(line => {
                    reportContainer.appendChild(document.createTextNode(line));
                    reportContainer.appendChild(document.createElement("br"));
                });
            }
        }
        else if (this.state.accessToken !== "" && this.state.embedUrl !== "") {

            const embedConfiguration: IEmbedConfiguration = {
                type: "report",
                tokenType: models.TokenType.Aad,
                accessToken,
                embedUrl,
                id: config.reportId,
                /*
                // Enable this setting to remove gray shoulders from embedded report
                settings: {
                    background: models.BackgroundType.Transparent
                }
                */
            };

            const report = powerbi.embed(reportContainer, embedConfiguration);

            // Clear any other loaded handler events
            report.off("loaded");

            // Triggers when a content schema is successfully loaded
            report.on("loaded", function () {
                console.log("Report load successful");
            });

            // Clear any other rendered handler events
            report.off("rendered");

            // Triggers when a content is successfully embedded in UI
            report.on("rendered", function () {
                console.log("Report render successful");
            });

            // Clear any other error handler event
            report.off("error");

            // Below patch of code is for handling errors that occur during embedding
            report.on("error", function (event) {
                const errorMsg = event.detail;

                // Use errorMsg variable to log error in any destination of choice
                console.error(errorMsg);
            });

            exportButton = (
                <div style={{ textAlign: "center", margin: "20px" }}>
                    <button
                        className="export-btn"
                        onClick={() => this.handleExport()}
                        disabled={this.state.isExporting}
                    >
                        {this.state.isExporting ? "Exporting..." : "Export Report (PDF)"}
                    </button>
                    {this.state.exportError && (
                        <div style={{ color: "red", marginTop: "10px" }}>
                            {this.state.exportError}
                        </div>
                    )}
                </div>
            );
        }

        return (
            <div>
                {exportButton}
                {loading}
            </div>
        );
    }

    async handleExport(): Promise<void> {
        this.setState({ isExporting: true, exportError: null });
        const { accessToken } = this.state;

        try {
            // 1. Start Export
            const startResponse = await fetch("/api/export?action=start", {
                method: "POST",
                headers: {
                    "Authorization": `Bearer ${accessToken}`,
                    "Content-Type": "application/json"
                },
                body: JSON.stringify({
                    workspaceId: config.workspaceId,
                    reportId: config.reportId,
                    format: "PDF"
                })
            });

            if (!startResponse.ok) throw new Error("Failed to start export");
            const startData = await startResponse.json();
            const exportId = startData.id;

            // 2. Poll Status
            let status = "NotStarted";
            let resourceLocation = "";

            while (status !== "Succeeded" && status !== "Failed") {
                await new Promise(resolve => setTimeout(resolve, 5000)); // Wait 5 seconds

                const pollResponse = await fetch(`/api/export?action=poll&workspaceId=${config.workspaceId}&reportId=${config.reportId}&exportId=${exportId}`, {
                    method: "GET",
                    headers: {
                        "Authorization": `Bearer ${accessToken}`
                    }
                });

                if (!pollResponse.ok) throw new Error("Failed to poll export status");
                const pollData = await pollResponse.json();
                status = pollData.status;
                resourceLocation = pollData.resourceLocation;
            }

            if (status === "Failed") throw new Error("Export failed");

            // 3. Download File
            // Create a temporary link to trigger download
            // Note: If CORS blocks this direct download, we would need to implement proxying in api/export.js
            const a = document.createElement("a");
            a.href = resourceLocation;
            a.download = "report.pdf";
            document.body.appendChild(a);
            a.click();
            a.remove();

        } catch (error) {
            console.error("Export failed:", error);
            this.setState({ exportError: "Export failed. Please try again later." });
        } finally {
            this.setState({ isExporting: false });
        }
    }

    // React function
    componentDidMount(): void {

        if (reportRef !== null) {
            reportContainer = reportRef["current"];
        }

        // User input - null check
        if (config.workspaceId === "" || config.reportId === "") {
            this.setState({ error: ["Please assign values to workspace Id and report Id in Config.ts file"] })
        } else {

            // Authenticate the user and generate the access token
            this.authenticate();

        }
    }

    // React function
    componentWillUnmount(): void {
        powerbi.reset(reportContainer);
    }

    // Authenticating to get the access token
    authenticate(): void {
        const thisObj = this;

        const msalConfig = {
            auth: {
                clientId: config.clientId
            }
        };

        const loginRequest = {
            scopes: config.scopes
        };

        const msalInstance: UserAgentApplication = new UserAgentApplication(msalConfig);

        function successCallback(response: AuthResponse): void {

            if (response.tokenType === "id_token") {
                thisObj.authenticate();

            } else if (response.tokenType === "access_token") {

                accessToken = response.accessToken;
                thisObj.setUsername(response.account.name);
                thisObj.getembedUrl();

            } else {

                thisObj.setState({ error: [("Token type is: " + response.tokenType)] });
            }
        }

        function failCallBack(error: AuthError): void {

            thisObj.setState({ error: ["Redirect error: " + error] });
        }

        msalInstance.handleRedirectCallback(successCallback, failCallBack);

        // check if there is a cached user
        if (msalInstance.getAccount()) {

            // get access token silently from cached id-token
            msalInstance.acquireTokenSilent(loginRequest)
                .then((response: AuthResponse) => {

                    // get access token from response: response.accessToken
                    accessToken = response.accessToken;
                    this.setUsername(response.account.name);
                    this.getembedUrl();
                })
                .catch((err: AuthError) => {

                    // refresh access token silently from cached id-token
                    // makes the call to handleredirectcallback
                    if (err.name === "InteractionRequiredAuthError") {
                        msalInstance.acquireTokenRedirect(loginRequest);
                    }
                    else {
                        thisObj.setState({ error: [err.toString()] })
                    }
                });
        } else {

            // user is not logged in or cached, you will need to log them in to acquire a token
            msalInstance.loginRedirect(loginRequest);
        }
    }

    // Power BI REST API call to get the embed URL of the report
    getembedUrl(): void {
        const thisObj: this = this;

        fetch("https://api.powerbi.com/v1.0/myorg/groups/" + config.workspaceId + "/reports/" + config.reportId, {
            headers: {
                "Authorization": "Bearer " + accessToken
            },
            method: "GET"
        })
            .then(function (response) {
                const errorMessage: string[] = [];
                errorMessage.push("Error occurred while fetching the embed URL of the report")
                errorMessage.push("Request Id: " + response.headers.get("requestId"));

                response.json()
                    .then(function (body) {
                        // Successful response
                        if (response.ok) {
                            embedUrl = body["embedUrl"];
                            thisObj.setState({ accessToken: accessToken, embedUrl: embedUrl });
                        }
                        // If error message is available
                        else {
                            errorMessage.push("Error " + response.status + ": " + body.error.code);

                            thisObj.setState({ error: errorMessage });
                        }

                    })
                    .catch(function () {
                        errorMessage.push("Error " + response.status + ":  An error has occurred");

                        thisObj.setState({ error: errorMessage });
                    });
            })
            .catch(function (error) {

                // Error in making the API call
                thisObj.setState({ error: error });
            })
    }

    // Show username in the UI
    setUsername(username: string): void {
        const welcome = document.getElementById("welcome");
        if (welcome !== null)
            welcome.innerText = "Welcome, " + username;
    }
}

export default App;