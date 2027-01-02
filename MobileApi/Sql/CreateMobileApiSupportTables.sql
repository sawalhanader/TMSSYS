SET ANSI_NULLS ON;
SET QUOTED_IDENTIFIER ON;
GO

IF OBJECT_ID(N'dbo.LoginAuth', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.LoginAuth
    (
        Id INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_LoginAuth PRIMARY KEY,
        code INT NOT NULL,
        [datetime] DATETIME NOT NULL,
        [user] INT NOT NULL,
        used BIT NOT NULL CONSTRAINT DF_LoginAuth_used DEFAULT (0)
    );
END;
GO

IF NOT EXISTS
(
    SELECT 1 FROM sys.indexes
    WHERE object_id = OBJECT_ID(N'dbo.LoginAuth')
      AND name = N'IX_LoginAuth_User_Used_Date'
)
BEGIN
    CREATE INDEX IX_LoginAuth_User_Used_Date
        ON dbo.LoginAuth ([user], used, [datetime] DESC)
        INCLUDE (code);
END;
GO

IF NOT EXISTS
(
    SELECT 1 FROM sys.indexes
    WHERE object_id = OBJECT_ID(N'dbo.LoginAuth')
      AND name = N'IX_LoginAuth_Code_Used_Date'
)
BEGIN
    CREATE INDEX IX_LoginAuth_Code_Used_Date
        ON dbo.LoginAuth (code, used, [datetime] DESC)
        INCLUDE ([user]);
END;
GO

IF OBJECT_ID(N'dbo.devices', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.devices
    (
        Id INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_devices PRIMARY KEY,
        [user] INT NOT NULL,
        onesignalId NVARCHAR(256) NOT NULL,
        os NVARCHAR(20) NOT NULL,
        [datetime] DATETIME NOT NULL
    );
END;
GO

IF NOT EXISTS
(
    SELECT 1 FROM sys.indexes
    WHERE object_id = OBJECT_ID(N'dbo.devices')
      AND name = N'IX_devices_user_onesignalId'
)
BEGIN
    CREATE INDEX IX_devices_user_onesignalId
        ON dbo.devices ([user], onesignalId);
END;
GO

IF OBJECT_ID(N'dbo.notifications', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.notifications
    (
        Id INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_notifications PRIMARY KEY,
        [user] INT NOT NULL,
        [text] NVARCHAR(MAX) NULL,
        [order] INT NULL,
        [datetime] DATETIME NOT NULL
    );
END;
GO

IF NOT EXISTS
(
    SELECT 1 FROM sys.indexes
    WHERE object_id = OBJECT_ID(N'dbo.notifications')
      AND name = N'IX_notifications_user_datetime'
)
BEGIN
    CREATE INDEX IX_notifications_user_datetime
        ON dbo.notifications ([user], [datetime] DESC);
END;
GO

IF OBJECT_ID(N'dbo.MobileBusDriverAccounts', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.MobileBusDriverAccounts
    (
        BusID INT NOT NULL,
        UserID INT NOT NULL,
        LinkedAt DATETIME2(0) NOT NULL CONSTRAINT DF_MobileBusDriverAccounts_LinkedAt DEFAULT (SYSDATETIME()),
        LinkedBy INT NULL,
        CONSTRAINT PK_MobileBusDriverAccounts PRIMARY KEY (BusID),
        CONSTRAINT UQ_MobileBusDriverAccounts_UserID UNIQUE (UserID),
        CONSTRAINT FK_MobileBusDriverAccounts_Bus
            FOREIGN KEY (BusID) REFERENCES dbo.Bus(tdid) ON DELETE CASCADE,
        CONSTRAINT FK_MobileBusDriverAccounts_User
            FOREIGN KEY (UserID) REFERENCES dbo.userr(ID)
    );
END;
GO
