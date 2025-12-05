codeunit 90100 "Sharepoint Int. Management"
{
    trigger OnRun()
    begin

    end;

    procedure GetOAuthToken() AuthToken: SecretText
    var
        HttpClient: HttpClient;
        HttpRequestBody: Text;
        HttpRequestMessage: HttpRequestMessage;
        HttpResponseMessage: HttpResponseMessage;
        HttpContent: HttpContent;
        Headers: HttpHeaders;
        ResponseText: Text;
        JsonToken: JsonToken;
        JsonResponse: JsonObject;
        JsonValue: JsonValue;
        TokenEndpoint: Text;
        Content: Text;
    begin
        // Define the token endpoint
        TokenEndpoint := StrSubstNo(
           'https://login.microsoftonline.com/%1/oauth2/v2.0/token',
           SharepointIntegrationSetup."Directory ID");

        // Define the request content
        Content :=
            'client_id=' + SharepointIntegrationSetup."Application ID" +
            '&scope=https%3A%2F%2Fgraph.microsoft.com%2F.default' +
            '&client_secret=' + SharepointIntegrationSetup."Client Secret" +
            '&grant_type=client_credentials';

        // Initialize the HTTP request
        HttpRequestMessage.SetRequestUri(TokenEndpoint);
        HttpRequestMessage.Method := 'POST';

        // Initialize the HTTP content
        HttpContent.WriteFrom(Content);
        HttpContent.GetHeaders(Headers);
        Headers.Remove('Content-Type');
        Headers.Add('Content-Type', 'application/x-www-form-urlencoded');
        HttpRequestMessage.Content := HttpContent;

        // Send the HTTP request
        if HttpClient.Send(HttpRequestMessage, HttpResponseMessage) then begin
            if HttpResponseMessage.IsSuccessStatusCode() then begin
                HttpResponseMessage.Content.ReadAs(ResponseText);
                JsonResponse.ReadFrom(ResponseText);
                if JsonResponse.Get('access_token', JsonToken) then begin
                    JsonValue := JsonToken.AsValue();
                    AuthToken := JsonValue.AsText();
                    exit(AuthToken);
                end else
                    Error('Failed to get access token from response');
            end else
                Error('Failed to get access token: %1', HttpResponseMessage.HttpStatusCode());
        end else
            Error('Failed to send HTTP request for access token');
    end;

    procedure GetSharepointDriveID() DriveID: Text
    var
        HttpClient: HttpClient;
        HttpRequestBody: Text;
        HttpRequestMessage: HttpRequestMessage;
        HttpResponseMessage: HttpResponseMessage;
        HttpContent: HttpContent;
        Headers: HttpHeaders;
        ResponseText: Text;
        JsonToken: JsonToken;
        JsonResponse: JsonObject;
        JsonValue: JsonValue;
        SharePointDriveUrl: Text;
        Content: Text;
        AuthToken: SecretText;
    begin
        // Get OAuth token
        AuthToken := GetOAuthToken();

        if AuthToken.IsEmpty() then
            Error('Failed to obtain access token.');

        // Define the endpoint to get the Drive ID
        SharePointDriveUrl := StrSubstNo(
           'https://graph.microsoft.com/v1.0/sites/%1/drive',
           SharepointIntegrationSetup."Sharepoint Site ID");

        // Initialize the HTTP request
        HttpRequestMessage.Method := 'GET';
        HttpRequestMessage.SetRequestUri(SharePointDriveUrl);

        // Initialize the HTTP content
        HttpRequestMessage.GetHeaders(Headers);
        Headers.Add('Authorization', SecretStrSubstNo('Bearer %1', AuthToken));
        Headers.Add('Accept', 'application/json');

        // Send the HTTP request
        if HttpClient.Send(HttpRequestMessage, HttpResponseMessage) then begin
            if HttpResponseMessage.IsSuccessStatusCode() then begin
                HttpResponseMessage.Content.ReadAs(ResponseText);
                JsonResponse.ReadFrom(ResponseText);
                if JsonResponse.Get('id', JsonToken) then begin
                    JsonValue := JsonToken.AsValue();
                    DriveID := JsonValue.AsText();
                    exit(DriveID);
                end else
                    Error('Failed to get Drive ID from response');
            end else
                Error('Failed to get Drive ID: %1', HttpResponseMessage.HttpStatusCode());
        end else
            Error('Failed to send HTTP request for Drive ID');
    end;

    procedure UploadFileToSharePoint(FileName: Text; FileInStream: InStream)
    var
        HttpClient: HttpClient;
        HttpRequestMessage: HttpRequestMessage;
        HttpResponseMessage: HttpResponseMessage;
        Headers: HttpHeaders;
        ContentHeader: HttpHeaders;
        RequestContent: HttpContent;
        JsonResponse: JsonObject;
        AuthToken: SecretText;
        SharePointFileUrl: Text;
        ResponseText: Text;
        OutStream: OutStream;
        FileContent: InStream;
        TempBlob: Codeunit "Temp Blob";
        TenantMedia: Record "Tenant Media";
        MimeType: Text;
    begin
        GetSharepointIntegrationSetup();

        // Get OAuth token
        AuthToken := GetOAuthToken();

        if AuthToken.IsEmpty() then
            Error('Failed to obtain access token.');

        // Define the SharePoint folder URL
        SharePointFileUrl := StrSubstNo('https://graph.microsoft.com/v1.0/sites/%1/drives/%2/root:/%3/%4:/content',
              SharepointIntegrationSetup."Sharepoint Site ID",
              SharepointIntegrationSetup."Sharepoint Drive ID",
              SharepointIntegrationSetup."Sharepoint Folder Path",
              FileName);

        // Initialize the HTTP request
        HttpRequestMessage.SetRequestUri(SharePointFileUrl);
        HttpRequestMessage.Method := 'PUT';
        HttpRequestMessage.GetHeaders(Headers);
        Headers.Add('Authorization', SecretStrSubstNo('Bearer %1', AuthToken));
        RequestContent.GetHeaders(ContentHeader);
        ContentHeader.Clear();
        MimeType := 'application/octet-stream';
        ContentHeader.Add('Content-Type', 'application/json');
        HttpRequestMessage.Content.WriteFrom(FileInStream);

        // Send the HTTP request
        if HttpClient.Send(HttpRequestMessage, HttpResponseMessage) then begin
            if HttpResponseMessage.IsSuccessStatusCode() then begin
                HttpResponseMessage.Content.ReadAs(ResponseText);
                JsonResponse.ReadFrom(ResponseText);
                Message('File "%1" uploaded successfully to SharePoint.', FileName);
            end else begin
                //Report errors!
                HttpResponseMessage.Content.ReadAs(ResponseText);
                Error('Failed to upload files to SharePoint: %1 %2', HttpResponseMessage.HttpStatusCode(), ResponseText);
            end;
        end else
            Error('Failed to send HTTP request to SharePoint');
    end;

    local procedure GetSharepointIntegrationSetup()
    begin
        SharepointIntegrationSetup.Get();
        SharepointIntegrationSetup.TestField("Application Id");
        SharepointIntegrationSetup.TestField("Client Secret");
        SharepointIntegrationSetup.TestField("Directory Id");
        SharepointIntegrationSetup.TestField("Sharepoint Site ID");
        SharepointIntegrationSetup.TestField("Sharepoint Folder Path");

        If SharepointIntegrationSetup."Sharepoint Drive Id" = '' then begin
            SharepointIntegrationSetup."Sharepoint Drive Id" := GetSharepointDriveID();
            SharepointIntegrationSetup.Modify();
        end;
    end;

    var
        SharepointIntegrationSetup: Record "Sharepoint Intergration Setup";
}