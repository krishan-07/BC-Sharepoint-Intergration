page 90100 "Sharepoint Integration Setup"
{
    AdditionalSearchTerms = 'Sharepoint Setup, Sharepoint Config';
    ApplicationArea = Basic, Suite;
    DeleteAllowed = false;
    InsertAllowed = false;
    PageType = Card;
    SourceTable = "Sharepoint Intergration Setup";
    UsageCategory = Administration;
    DataCaptionExpression = 'Sharepoint Integration Setup';

    layout
    {
        area(Content)
        {
            group(Authentication)
            {
                Caption = 'Authentication';
                field("Application ID"; Rec."Application Id")
                {
                    ApplicationArea = Basic, Suite;
                    ToolTip = 'Specifies the Application (Client) ID of the Azure AD app registration used for SharePoint integration.';
                }
                field("Directory ID"; Rec."Directory Id")
                {
                    ApplicationArea = Basic, Suite;
                    ToolTip = 'Specifies the Directory (Tenant) ID of the Azure AD tenant where the app registration is created.';
                }
                field("Client Secret"; Rec."Client Secret")
                {
                    ApplicationArea = Basic, Suite;
                    ToolTip = 'Specifies the Client Secret (application password) for the Azure AD app registration.';
                }
            }
            group(SharepointDetails)
            {
                Caption = 'SharePoint Details';
                field("Sharepoint Site ID"; Rec."Sharepoint Site Id")
                {
                    ApplicationArea = Basic, Suite;
                    ToolTip = 'Specifies the unique identifier of the SharePoint site to connect to.';
                }
                field("Sharepoint Drive ID"; Rec."Sharepoint Drive Id")
                {
                    ApplicationArea = Basic, Suite;
                    ToolTip = 'Specifies the unique identifier of the document library (drive) within the SharePoint site.';
                }
                field("Sharepoint Folder Path"; Rec."Sharepoint Folder Path")
                {
                    ApplicationArea = Basic, Suite;
                    ToolTip = 'Specifies the folder path within the SharePoint document library where files will be stored or retrieved.';
                }
            }
        }
    }

    actions
    {
        area(Processing)
        {
            action(UploadFile)
            {
                ApplicationArea = All;
                Caption = 'Upload file to SharePoint';
                PromotedCategory = Process;
                Promoted = true;
                trigger OnAction()

                var
                    FileMgt: Codeunit "File Management";
                    FileInStreamLocal: InStream;
                    FromFile: Text[100];
                    FileName: Text[100];
                    OutstreamLocal: OutStream;
                    TempBlob: Codeunit "Temp Blob";
                begin
                    // UploadIntoStream('', '', '', FromFile, FileInStreamLocal);
                    // if FromFile <> '' then begin
                    //     FileName := FileMgt.GetFileName(FromFile);
                    // end else
                    //     Error('Cannot upload file. No file selected.');

                    TempBlob.CreateOutStream(OutstreamLocal);
                    OutstreamLocal.WriteText('This is a test file uploaded to SharePoint from Business Central.');
                    TempBlob.CreateInStream(FileInStreamLocal);
                    FileName := 'TestFileFromBC.txt';

                    SharepointInmanagement.UploadFileToSharePoint(FileName, FileInStreamLocal);
                end;
            }
        }
    }

    trigger OnOpenPage()
    begin
        Rec.Reset();
        if not Rec.Get() then begin
            Rec.Init();
            Rec.Insert();
        end;

        xSharepointIntegrationSetup := Rec;
    end;

    var
        xSharepointIntegrationSetup: Record "Sharepoint Intergration Setup";
        SharepointInmanagement: Codeunit "Sharepoint Int. Management";
}