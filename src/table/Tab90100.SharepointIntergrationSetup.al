table 90100 "Sharepoint Intergration Setup"
{
    DataClassification = ToBeClassified;
    Caption = 'Sharepoint Integration';

    fields
    {
        field(1; "Primary Key"; Integer)
        {
            AllowInCustomizations = Never;
            Caption = 'Primary Key';
        }
        field(2; "Application Id"; Text[2048])
        {
            Caption = 'Application (Client) Id';
        }
        field(3; "Directory Id"; Text[2048])
        {
            Caption = 'Directory (Tenant) Id';
        }
        field(4; "Client Secret"; Text[2048])
        {
            Caption = 'Client Secret';
        }
        field(5; "Sharepoint Site Id"; Text[2048])
        {
            Caption = 'Sharepoint Site Id';
        }
        field(6; "Sharepoint Drive Id"; Text[2048])
        {
            Caption = 'Sharepoint Drive Id';
            Editable = false;
        }
        field(7; "Sharepoint Folder Path"; Text[2048])
        {
            Caption = 'Sharepoint Folder Path';
        }
    }

    keys
    {
        key(Key1; "Primary Key")
        {
            Clustered = true;
        }
    }
}