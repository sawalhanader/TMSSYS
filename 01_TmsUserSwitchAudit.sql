IF OBJECT_ID(N'dbo.TmsUserSwitchAudit', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.TmsUserSwitchAudit
    (
        AuditID BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
        AdminUserID INT NOT NULL,
        TargetUserID INT NOT NULL,
        Action VARCHAR(12) NOT NULL,
        ClientIP NVARCHAR(45) NULL,
        OccurredAtUTC DATETIME NOT NULL
            CONSTRAINT DF_TmsUserSwitchAudit_OccurredAtUTC DEFAULT (GETUTCDATE())
    );
END;
