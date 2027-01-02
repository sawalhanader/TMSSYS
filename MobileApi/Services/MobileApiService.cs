using System.Configuration;
using System.Data;
using System.Globalization;
using System.Security.Cryptography;
using Microsoft.Data.SqlClient;
using TMSSYS.MobileApi.Contracts;

namespace TMSSYS.MobileApi.Services;

internal sealed class MobileApiService : IMobileApiService
{
    private string ConnectionString =>
        System.Configuration.ConfigurationManager.ConnectionStrings["constr"]?.ConnectionString
        ?? Environment.GetEnvironmentVariable("SQLAZURECONNSTR_constr")
        ?? Environment.GetEnvironmentVariable("ConnectionStrings__constr")
        ?? throw new InvalidOperationException("The shared TMS connection string 'constr' is not configured.");

    public async Task<TmsMobileUser?> ValidatePasswordAsync(
        string loginValue,
        string password,
        CancellationToken cancellationToken)
    {
        var isNumericId = int.TryParse(loginValue, NumberStyles.None, CultureInfo.InvariantCulture, out var userId);
        const string driverSql = """
            SELECT TOP (1) ID, [Name], per
            FROM dbo.userr
            WHERE (
                LTRIM(RTRIM(ISNULL([Name], N''))) = @LoginName
                OR (@UseUserID = 1 AND ID = @UserID)
            )
            AND LTRIM(RTRIM(ISNULL([Password], N''))) = @Password
            AND per = @DriverRole;
            """;

        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand(driverSql, connection);
        command.Parameters.Add("@LoginName", SqlDbType.NVarChar, 100).Value = loginValue;
        command.Parameters.Add("@UseUserID", SqlDbType.Bit).Value = isNumericId;
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = isNumericId ? userId : -1;
        command.Parameters.Add("@Password", SqlDbType.NVarChar, 50).Value = password;
        command.Parameters.Add("@DriverRole", SqlDbType.Int).Value = MobileApiRoles.Driver;

        await using var reader = await command.ExecuteReaderAsync(cancellationToken);
        if (!await reader.ReadAsync(cancellationToken))
            return null;

        return ReadTmsUser(reader);
    }

    public async Task<TmsMobileUser?> ValidateAdministratorAsync(
        string loginValue,
        string password,
        CancellationToken cancellationToken)
    {
        var isNumericId = int.TryParse(loginValue, NumberStyles.None, CultureInfo.InvariantCulture, out var userId);
        const string sql = """
            SELECT TOP (1) ID, [Name], per
            FROM dbo.userr
            WHERE (
                LTRIM(RTRIM(ISNULL([Name], N''))) = @LoginName
                OR (@UseUserID = 1 AND ID = @UserID)
            )
            AND LTRIM(RTRIM(ISNULL([Password], N''))) = @Password
            AND per = @AdministratorRole;
            """;

        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand(sql, connection);
        command.Parameters.Add("@LoginName", SqlDbType.NVarChar, 100).Value = loginValue;
        command.Parameters.Add("@UseUserID", SqlDbType.Bit).Value = isNumericId;
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = isNumericId ? userId : -1;
        command.Parameters.Add("@Password", SqlDbType.NVarChar, 50).Value = password;
        command.Parameters.Add("@AdministratorRole", SqlDbType.Int).Value = MobileApiRoles.Administrator;

        await using var reader = await command.ExecuteReaderAsync(cancellationToken);
        return await reader.ReadAsync(cancellationToken) ? ReadTmsUser(reader) : null;
    }

    public async Task<TmsMobileUser?> ConsumeLoginCodeAsync(int code, CancellationToken cancellationToken)
    {
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var transaction = (SqlTransaction)await connection.BeginTransactionAsync(cancellationToken);

        const string selectSql = """
            SELECT TOP (1) la.Id, u.ID, u.per, u.[Name]
            FROM dbo.LoginAuth AS la WITH (UPDLOCK, ROWLOCK)
            INNER JOIN dbo.Userr AS u ON u.ID = la.[user]
            WHERE la.code = @Code
              AND la.used = 0
              AND la.[datetime] >= DATEADD(MINUTE, -1, SYSDATETIME())
              AND la.[datetime] <= DATEADD(SECOND, 5, SYSDATETIME())
              AND u.per = @DriverRole
            ORDER BY la.[datetime] DESC, la.Id DESC;
            """;

        int loginCodeId;
        TmsMobileUser user;
        await using (var command = new SqlCommand(selectSql, connection, transaction))
        {
            command.Parameters.Add("@Code", SqlDbType.Int).Value = code;
            command.Parameters.Add("@DriverRole", SqlDbType.Int).Value = MobileApiRoles.Driver;
            await using var reader = await command.ExecuteReaderAsync(cancellationToken);
            if (!await reader.ReadAsync(cancellationToken))
            {
                await transaction.RollbackAsync(cancellationToken);
                return null;
            }

            loginCodeId = reader.GetInt32(0);
            user = new TmsMobileUser(
                reader.GetInt32(1),
                reader.IsDBNull(2) ? 0 : Convert.ToInt32(reader.GetValue(2), CultureInfo.InvariantCulture),
                reader.IsDBNull(3) ? string.Empty : reader.GetString(3).Trim());
        }

        await using (var update = new SqlCommand(
            "UPDATE dbo.LoginAuth SET used = 1 WHERE Id = @Id AND used = 0;",
            connection,
            transaction))
        {
            update.Parameters.Add("@Id", SqlDbType.Int).Value = loginCodeId;
            if (await update.ExecuteNonQueryAsync(cancellationToken) != 1)
            {
                await transaction.RollbackAsync(cancellationToken);
                return null;
            }
        }

        await transaction.CommitAsync(cancellationToken);
        return user;
    }

    public async Task<TmsMobileUser?> GetTmsUserAsync(int userId, CancellationToken cancellationToken)
    {
        const string sql = "SELECT TOP (1) ID, [Name], per FROM dbo.userr WHERE ID = @UserID;";
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand(sql, connection);
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
        await using var reader = await command.ExecuteReaderAsync(cancellationToken);
        return await reader.ReadAsync(cancellationToken) ? ReadTmsUser(reader) : null;
    }

    public async Task<(int Code, int Id)?> GenerateLoginCodeAsync(
        int userId,
        CancellationToken cancellationToken)
    {
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var transaction = (SqlTransaction)await connection.BeginTransactionAsync(
            IsolationLevel.Serializable,
            cancellationToken);

        await using (var userCheck = new SqlCommand(
            "SELECT COUNT(*) FROM dbo.userr WHERE ID = @UserID AND per = @DriverRole;",
            connection,
            transaction))
        {
            userCheck.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
            userCheck.Parameters.Add("@DriverRole", SqlDbType.Int).Value = MobileApiRoles.Driver;
            if (Convert.ToInt32(await userCheck.ExecuteScalarAsync(cancellationToken), CultureInfo.InvariantCulture) == 0)
            {
                await transaction.RollbackAsync(cancellationToken);
                return null;
            }
        }

        const string retireCodesSql = """
            UPDATE dbo.LoginAuth
            SET used = 1
            WHERE used = 0
              AND ([user] = @UserID OR [datetime] < DATEADD(MINUTE, -1, SYSDATETIME()));
            """;
        await using (var retireCodes = new SqlCommand(retireCodesSql, connection, transaction))
        {
            retireCodes.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
            await retireCodes.ExecuteNonQueryAsync(cancellationToken);
        }

        int code;
        do
        {
            code = RandomNumberGenerator.GetInt32(100000, 1000000);
            await using var codeCheck = new SqlCommand(
                """
                SELECT COUNT(*)
                FROM dbo.LoginAuth WITH (UPDLOCK, HOLDLOCK)
                WHERE code = @Code
                  AND used = 0
                  AND [datetime] >= DATEADD(MINUTE, -1, SYSDATETIME());
                """,
                connection,
                transaction);
            codeCheck.Parameters.Add("@Code", SqlDbType.Int).Value = code;
            if (Convert.ToInt32(
                    await codeCheck.ExecuteScalarAsync(cancellationToken),
                    CultureInfo.InvariantCulture) == 0)
                break;
        } while (true);

        const string insertSql = """
            INSERT INTO dbo.LoginAuth (code, [datetime], [user], used)
            OUTPUT INSERTED.Id
            VALUES (@Code, CAST(SYSDATETIME() AS datetime2(0)), @UserID, 0);
            """;
        int id;
        await using (var insert = new SqlCommand(insertSql, connection, transaction))
        {
            insert.Parameters.Add("@Code", SqlDbType.Int).Value = code;
            insert.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
            id = Convert.ToInt32(await insert.ExecuteScalarAsync(cancellationToken), CultureInfo.InvariantCulture);
        }

        await transaction.CommitAsync(cancellationToken);
        return (code, id);
    }

    public async Task<bool?> IsLoginCodeUsedAsync(int loginCodeId, CancellationToken cancellationToken)
    {
        const string sql = "SELECT used FROM dbo.LoginAuth WHERE Id = @Id;";
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand(sql, connection);
        command.Parameters.Add("@Id", SqlDbType.Int).Value = loginCodeId;
        var value = await command.ExecuteScalarAsync(cancellationToken);
        return value is null || value is DBNull ? null : Convert.ToBoolean(value, CultureInfo.InvariantCulture);
    }

    public async Task<MobileEmployeePageResponse> GetEmployeesAsync(
        int? employeeId,
        string? query,
        int page,
        int pageSize,
        CancellationToken cancellationToken)
    {
        var where = new List<string>();
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);

        await using var countCommand = new SqlCommand();
        countCommand.Connection = connection;
        AddEmployeeFilters(countCommand, where, employeeId, query);
        countCommand.CommandText = "SELECT COUNT(*) FROM dbo.Employee AS e " +
            (where.Count == 0 ? string.Empty : "WHERE " + string.Join(" AND ", where));
        var totalRecords = Convert.ToInt32(
            await countCommand.ExecuteScalarAsync(cancellationToken),
            CultureInfo.InvariantCulture);

        await using var listCommand = new SqlCommand();
        listCommand.Connection = connection;
        AddEmployeeFilters(listCommand, where, employeeId, query);
        var startRow = ((page - 1) * pageSize) + 1;
        var endRow = page * pageSize;
        listCommand.Parameters.Add("@StartRow", SqlDbType.Int).Value = startRow;
        listCommand.Parameters.Add("@EndRow", SqlDbType.Int).Value = endRow;
        var whereClause = where.Count == 0 ? string.Empty : "WHERE " + string.Join(" AND ", where);
        // SQL Server 2008 (compatibility level 100) does not support OFFSET/FETCH.
        listCommand.CommandText = $"""
            WITH PagedEmployees AS (
                SELECT
                    e.EMPLOYEE_NUMBER AS id,
                    CONVERT(nvarchar(50), e.EMPLOYEE_NUMBER) AS employment_number,
                    e.EMPLOYEE_NAME AS name,
                    e.[ARABIC NAME] AS arabic_name,
                    e.LOCATION AS street,
                    CAST(NULL AS nvarchar(50)) AS area,
                    CAST(NULL AS nvarchar(50)) AS governorate,
                    CAST(location.Longitude AS float) AS longitude,
                    CAST(location.Latitude AS float) AS latitude,
                    ROW_NUMBER() OVER (ORDER BY e.EMPLOYEE_NAME ASC, e.EMPLOYEE_NUMBER ASC) AS rn
                FROM dbo.Employee AS e
                OUTER APPLY (
                    SELECT TOP (1) gp.Longitude, gp.Latitude
                    FROM dbo.GeofencePoints AS gp
                    WHERE gp.ID = e.EMPLOYEE_NUMBER
                ) AS location
                {whereClause}
            )
            SELECT id, employment_number, name, arabic_name, street, area, governorate, longitude, latitude
            FROM PagedEmployees
            WHERE rn BETWEEN @StartRow AND @EndRow
            ORDER BY rn;
            """;

        var employees = new List<MobileEmployeeResponse>();
        await using (var reader = await listCommand.ExecuteReaderAsync(cancellationToken))
        {
            while (await reader.ReadAsync(cancellationToken))
            {
                employees.Add(new MobileEmployeeResponse(
                    Convert.ToInt32(reader["id"], CultureInfo.InvariantCulture),
                    ValueAsString(reader["employment_number"]),
                    ValueAsString(reader["name"]),
                    ValueAsString(reader["arabic_name"]),
                    ValueAsString(reader["street"]),
                    ValueAsString(reader["area"]),
                    ValueAsString(reader["governorate"]),
                    ReadNullableDouble(reader, "longitude"),
                    ReadNullableDouble(reader, "latitude")));
            }
        }

        return new MobileEmployeePageResponse(
            employees,
            new MobilePaginationResponse(page, pageSize, totalRecords,
                totalRecords == 0 ? 0 : (int)Math.Ceiling(totalRecords / (double)pageSize)));
    }

    public async Task<IReadOnlyList<MobileDispatchOrderResponse>> GetDispatchOrdersAsync(
        int userId,
        DateOnly date,
        CancellationToken cancellationToken)
    {
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = CreateOrderCommand(connection, userId,
            "AND o.[DATE] = @Date");
        command.Parameters.Add("@Date", SqlDbType.Date).Value = date.ToDateTime(TimeOnly.MinValue);
        var orders = await ReadOrdersAsync(command, cancellationToken);
        var employees = await ReadOrderEmployeesAsync(connection, orders, cancellationToken);

        return orders.Select(order =>
        {
            var assignedEmployees = employees.GetValueOrDefault(order.Id) ?? new List<MobileOrderEmployeeResponse>();
            return new MobileDispatchOrderResponse(
                order.Id,
                FormatDateTime(order.DateTime),
                order.CreatedBy ?? 0,
                false,
                order.Notes ?? string.Empty,
                null,
                FormatTime(order.StartTime),
                FormatTime(order.PickupTime),
                FormatTime(order.EndTime),
                order.StartKm,
                order.EndKm,
                order.VehiclePlate,
                order.CreatedByName ?? string.Empty,
                order.DriverName ?? string.Empty,
                string.Join(", ", assignedEmployees.Select(employee => employee.Name).Where(name => !string.IsNullOrWhiteSpace(name))));
        }).ToArray();
    }

    public async Task<IReadOnlyList<MobileOrderResponse>> GetOrdersAsync(
        int userId,
        long? orderId,
        DateOnly? startDate,
        DateOnly? endDate,
        string? search,
        CancellationToken cancellationToken)
    {
        var conditions = new List<string>();
        if (orderId.HasValue)
            conditions.Add("o.orderID = @OrderID");
        if (startDate.HasValue)
            conditions.Add("o.[DATE] >= @StartDate");
        if (endDate.HasValue)
            conditions.Add("o.[DATE] <= @EndDate");
        if (!string.IsNullOrWhiteSpace(search))
            conditions.Add("(o.Notes LIKE @Search OR o.DriverName LIKE @Search OR o.Bus LIKE @Search OR CAST(o.orderID AS nvarchar(30)) LIKE @Search)");

        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = CreateOrderCommand(
            connection,
            userId,
            conditions.Count == 0 ? string.Empty : "AND " + string.Join(" AND ", conditions));
        if (orderId.HasValue)
            command.Parameters.Add("@OrderID", SqlDbType.BigInt).Value = orderId.Value;
        if (startDate.HasValue)
            command.Parameters.Add("@StartDate", SqlDbType.Date).Value = startDate.Value.ToDateTime(TimeOnly.MinValue);
        if (endDate.HasValue)
            command.Parameters.Add("@EndDate", SqlDbType.Date).Value = endDate.Value.ToDateTime(TimeOnly.MinValue);
        if (!string.IsNullOrWhiteSpace(search))
            command.Parameters.Add("@Search", SqlDbType.NVarChar, 256).Value = "%" + search.Trim() + "%";

        var orders = await ReadOrdersAsync(command, cancellationToken);
        var employees = await ReadOrderEmployeesAsync(connection, orders, cancellationToken);
        return orders.Select(order => new MobileOrderResponse(
            order.Id,
            FormatDateTime(order.DateTime),
            order.CreatedBy,
            false,
            order.Notes,
            null,
            FormatTime(order.StartTime),
            FormatTime(order.PickupTime),
            FormatTime(order.EndTime),
            order.StartKm,
            order.EndKm,
            order.CreatedByName,
            string.IsNullOrWhiteSpace(order.DriverName)
                ? null
                : new MobileOrderDriverResponse(order.DriverId, order.DriverName),
            new MobileOrderVehicleResponse(order.VehiclePlate, order.VehiclePlateDisplay),
            employees.GetValueOrDefault(order.Id) ?? new List<MobileOrderEmployeeResponse>())).ToArray();
    }

    public async Task<bool> UpdateOrderKilometersAsync(
        int userId,
        long orderId,
        int? startKm,
        int? endKm,
        CancellationToken cancellationToken)
    {
        var updates = new List<string>();
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand { Connection = connection };

        if (startKm.HasValue)
        {
            updates.Add("startkm = @StartKM");
            command.Parameters.Add("@StartKM", SqlDbType.Int).Value = startKm.Value;
        }
        if (endKm.HasValue)
        {
            updates.Add("endkm = @EndKM");
            command.Parameters.Add("@EndKM", SqlDbType.Int).Value = endKm.Value;
        }
        if (updates.Count == 0)
            return false;

        if (orderId <= 0 || orderId > int.MaxValue)
            return false;

        command.Parameters.Add("@OrderID", SqlDbType.Int).Value = (int)orderId;
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
        command.CommandText = $"""
            UPDATE o
            SET {string.Join(", ", updates)}
            FROM dbo.ORDERinfo AS o
            WHERE o.orderID = @OrderID
              AND EXISTS (
                  SELECT 1
                  FROM dbo.MobileBusDriverAccounts AS assignment
                  INNER JOIN dbo.bus AS assignedBus ON assignedBus.tdid = assignment.BusID
                  WHERE assignment.UserID = @UserID
                    AND LTRIM(RTRIM(ISNULL(assignedBus.Bus, N''))) =
                        LTRIM(RTRIM(ISNULL(o.Bus, N'')))
              );
            """;
        return await command.ExecuteNonQueryAsync(cancellationToken) == 1;
    }

    public async Task<bool> RegisterDeviceAsync(
        int userId,
        string oneSignalId,
        string deviceOs,
        CancellationToken cancellationToken)
    {
        const string sql = """
            IF EXISTS (
                SELECT 1 FROM dbo.devices WITH (UPDLOCK, HOLDLOCK)
                WHERE [user] = @UserID AND onesignalId = @OneSignalID
            )
                UPDATE dbo.devices
                SET os = @DeviceOS, [datetime] = CAST(SYSDATETIME() AS datetime2(0))
                WHERE [user] = @UserID AND onesignalId = @OneSignalID;
            ELSE
                INSERT INTO dbo.devices ([user], onesignalId, os, [datetime])
                VALUES (@UserID, @OneSignalID, @DeviceOS, CAST(SYSDATETIME() AS datetime2(0)));
            """;
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand(sql, connection);
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
        command.Parameters.Add("@OneSignalID", SqlDbType.NVarChar, 256).Value = oneSignalId;
        command.Parameters.Add("@DeviceOS", SqlDbType.NVarChar, 20).Value = deviceOs;
        await command.ExecuteNonQueryAsync(cancellationToken);
        return true;
    }

    public async Task<IReadOnlyList<MobileNotificationResponse>> GetNotificationsAsync(
        int userId,
        CancellationToken cancellationToken)
    {
        const string sql = """
            SELECT Id, [user], [text], [order], [datetime]
            FROM dbo.notifications
            WHERE [user] = @UserID
            ORDER BY [datetime] DESC;
            """;
        await using var connection = new SqlConnection(ConnectionString);
        await connection.OpenAsync(cancellationToken);
        await using var command = new SqlCommand(sql, connection);
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
        var notifications = new List<MobileNotificationResponse>();
        await using var reader = await command.ExecuteReaderAsync(cancellationToken);
        while (await reader.ReadAsync(cancellationToken))
        {
            notifications.Add(new MobileNotificationResponse(
                Convert.ToInt32(reader["Id"], CultureInfo.InvariantCulture),
                Convert.ToInt32(reader["user"], CultureInfo.InvariantCulture),
                ValueAsString(reader["text"]) ?? string.Empty,
                reader.IsDBNull(reader.GetOrdinal("order")) ? 0 :
                    Convert.ToInt32(reader["order"], CultureInfo.InvariantCulture),
                Convert.ToDateTime(reader["datetime"], CultureInfo.InvariantCulture)
                    .ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture)));
        }
        return notifications;
    }

    private static void AddEmployeeFilters(
        SqlCommand command,
        List<string> where,
        int? employeeId,
        string? query)
    {
        where.Clear();
        if (employeeId.HasValue)
        {
            where.Add("e.EMPLOYEE_NUMBER = @EmployeeID");
            command.Parameters.Add("@EmployeeID", SqlDbType.Int).Value = employeeId.Value;
        }
        else if (!string.IsNullOrWhiteSpace(query))
        {
            if (long.TryParse(query, NumberStyles.None, CultureInfo.InvariantCulture, out var employmentNumber))
            {
                where.Add("e.EMPLOYEE_NUMBER = @EmploymentNumber");
                command.Parameters.Add("@EmploymentNumber", SqlDbType.BigInt).Value = employmentNumber;
            }
            else
            {
                where.Add("(e.EMPLOYEE_NAME LIKE @Search OR e.[ARABIC NAME] LIKE @Search OR e.LOCATION LIKE @Search)");
                command.Parameters.Add("@Search", SqlDbType.NVarChar, 256).Value = "%" + query.Trim() + "%";
            }
        }
    }

    private static SqlCommand CreateOrderCommand(SqlConnection connection, int userId, string extraConditions)
    {
        var command = new SqlCommand($"""
            SELECT
                o.orderID AS id,
                CAST(o.[DATE] AS datetime2) AS [datetime],
                o.CreatorID AS created_by,
                o.Notes AS notes,
                CAST(NULL AS bigint) AS vlink_id,
                (SELECT MIN(p.PICKUPTIME)
                 FROM dbo.ORDERPICKUP AS p
                 WHERE p.orderID = o.orderID) AS pickup_time,
                o.StartTime AS start_time,
                o.EndTime AS end_time,
                o.startkm AS start_km,
                o.endkm AS end_km,
                CAST(NULL AS int) AS driver_id,
                o.DriverName AS driver_name,
                creator.[Name] AS created_by_name,
                o.Bus AS vehicle_plate,
                o.Bus AS vehicle_plate_display
            FROM dbo.ORDERinfo AS o
            LEFT JOIN dbo.userr AS creator ON o.CreatorID = creator.ID
            WHERE 1 = 1
              AND EXISTS (
                  SELECT 1
                  FROM dbo.MobileBusDriverAccounts AS assignment
                  INNER JOIN dbo.Bus AS assignedBus ON assignedBus.tdid = assignment.BusID
                  WHERE assignment.UserID = @UserID
                    AND LTRIM(RTRIM(ISNULL(assignedBus.Bus, N''))) =
                        LTRIM(RTRIM(ISNULL(o.Bus, N'')))
              )
            {extraConditions}
            ORDER BY o.[DATE] DESC, o.orderID DESC;
            """, connection);
        command.Parameters.Add("@UserID", SqlDbType.Int).Value = userId;
        return command;
    }

    private static async Task<List<OrderRow>> ReadOrdersAsync(SqlCommand command, CancellationToken cancellationToken)
    {
        var orders = new List<OrderRow>();
        await using var reader = await command.ExecuteReaderAsync(cancellationToken);
        while (await reader.ReadAsync(cancellationToken))
        {
            orders.Add(new OrderRow(
                Convert.ToInt64(reader["id"], CultureInfo.InvariantCulture),
                reader.IsDBNull(reader.GetOrdinal("datetime")) ? null :
                    Convert.ToDateTime(reader["datetime"], CultureInfo.InvariantCulture),
                ReadNullableInt(reader, "created_by"),
                ValueAsString(reader["notes"]),
                reader["start_time"],
                reader["end_time"],
                reader["pickup_time"],
                ReadNullableInt(reader, "start_km"),
                ReadNullableInt(reader, "end_km"),
                ReadNullableInt(reader, "driver_id"),
                ValueAsString(reader["driver_name"]),
                ValueAsString(reader["created_by_name"]),
                ValueAsString(reader["vehicle_plate"])));
        }
        return orders;
    }

    private static async Task<Dictionary<long, List<MobileOrderEmployeeResponse>>> ReadOrderEmployeesAsync(
        SqlConnection connection,
        IReadOnlyList<OrderRow> orders,
        CancellationToken cancellationToken)
    {
        var result = orders.ToDictionary(order => order.Id, _ => new List<MobileOrderEmployeeResponse>());
        if (orders.Count == 0)
            return result;

        // SQL Server 2008 (compatibility level 100) does not support TRY_CONVERT.
        // Batch queries to stay well below SQL Server's 2100-parameter limit.
        const int batchSize = 500;
        for (var offset = 0; offset < orders.Count; offset += batchSize)
        {
            var batch = orders.Skip(offset).Take(batchSize).ToArray();
            var parameterNames = batch.Select((_, index) => "@OrderID" + index.ToString(CultureInfo.InvariantCulture)).ToArray();
            var commandText = $"""
                WITH Waypoints AS (
                    SELECT
                        p.orderID,
                        p.SortOrder,
                        CASE
                            WHEN NULLIF(LTRIM(RTRIM(p.ID)), N'') IS NOT NULL
                                 AND LTRIM(RTRIM(p.ID)) NOT LIKE N'%[^0-9]%'
                                 AND LEN(LTRIM(RTRIM(p.ID))) BETWEEN 1 AND 9
                            THEN CAST(LTRIM(RTRIM(p.ID)) AS int)
                            ELSE NULL
                        END AS employee_id,
                        CAST(0 AS bit) AS dropoff,
                        p.ID AS employment_number,
                        p.NAME AS name,
                        p.[ADD] AS street,
                        CAST(NULL AS nvarchar(50)) AS area,
                        CAST(NULL AS nvarchar(50)) AS governorate,
                        CAST(geo.Longitude AS float) AS longitude,
                        CAST(geo.Latitude AS float) AS latitude,
                        CAST(NULL AS nvarchar(50)) AS raw_longitude,
                        CAST(NULL AS nvarchar(50)) AS raw_latitude
                    FROM dbo.ORDERPICKUP AS p
                    OUTER APPLY (
                        SELECT TOP (1) gp.Longitude, gp.Latitude
                        FROM dbo.GeofencePoints AS gp
                        WHERE gp.ID = CASE
                            WHEN NULLIF(LTRIM(RTRIM(p.ID)), N'') IS NOT NULL
                                 AND LTRIM(RTRIM(p.ID)) NOT LIKE N'%[^0-9]%'
                                 AND LEN(LTRIM(RTRIM(p.ID))) BETWEEN 1 AND 9
                            THEN CAST(LTRIM(RTRIM(p.ID)) AS int)
                            ELSE NULL
                        END
                    ) AS geo
                    WHERE p.orderID IN ({string.Join(", ", parameterNames)})

                    UNION ALL

                    SELECT
                        a.orderID,
                        a.SortOrder,
                        CASE
                            WHEN NULLIF(LTRIM(RTRIM(a.ID)), N'') IS NOT NULL
                                 AND LTRIM(RTRIM(a.ID)) NOT LIKE N'%[^0-9]%'
                                 AND LEN(LTRIM(RTRIM(a.ID))) BETWEEN 1 AND 9
                            THEN CAST(LTRIM(RTRIM(a.ID)) AS int)
                            ELSE NULL
                        END AS employee_id,
                        CAST(1 AS bit) AS dropoff,
                        a.ID AS employment_number,
                        a.NAME AS name,
                        a.[ADD] AS street,
                        CAST(NULL AS nvarchar(50)) AS area,
                        CAST(NULL AS nvarchar(50)) AS governorate,
                        CAST(geo.Longitude AS float) AS longitude,
                        CAST(geo.Latitude AS float) AS latitude,
                        LTRIM(RTRIM(mobileLocation.xloc)) AS raw_longitude,
                        LTRIM(RTRIM(mobileLocation.yloc)) AS raw_latitude
                    FROM dbo.ORDERARRIVAL AS a
                    OUTER APPLY (
                        SELECT TOP (1) gp.Longitude, gp.Latitude
                        FROM dbo.GeofencePoints AS gp
                        WHERE gp.ID = CASE
                            WHEN NULLIF(LTRIM(RTRIM(a.ID)), N'') IS NOT NULL
                                 AND LTRIM(RTRIM(a.ID)) NOT LIKE N'%[^0-9]%'
                                 AND LEN(LTRIM(RTRIM(a.ID))) BETWEEN 1 AND 9
                            THEN CAST(LTRIM(RTRIM(a.ID)) AS int)
                            ELSE NULL
                        END
                    ) AS geo
                    OUTER APPLY (
                        SELECT TOP (1) m.xloc, m.yloc
                        FROM dbo.mobile AS m
                        WHERE m.id = CASE
                            WHEN NULLIF(LTRIM(RTRIM(a.ID)), N'') IS NOT NULL
                                 AND LTRIM(RTRIM(a.ID)) NOT LIKE N'%[^0-9]%'
                                 AND LEN(LTRIM(RTRIM(a.ID))) BETWEEN 1 AND 9
                            THEN CAST(LTRIM(RTRIM(a.ID)) AS int)
                            ELSE NULL
                        END
                    ) AS mobileLocation
                    WHERE a.orderID IN ({string.Join(", ", parameterNames)})
                )
                SELECT
                    orderID,
                    ROW_NUMBER() OVER (
                        PARTITION BY orderID
                        ORDER BY dropoff, CASE WHEN SortOrder IS NULL THEN 1 ELSE 0 END,
                            SortOrder, employment_number, name
                    ) AS assignment_id,
                    employee_id, dropoff, employment_number, name, street, area, governorate,
                    longitude, latitude, raw_longitude, raw_latitude
                FROM Waypoints
                ORDER BY orderID, assignment_id;
                """;
            await using var command = new SqlCommand(commandText, connection);
            for (var index = 0; index < batch.Length; index++)
                command.Parameters.Add(parameterNames[index], SqlDbType.Int).Value = (int)batch[index].Id;

            await using var reader = await command.ExecuteReaderAsync(cancellationToken);
            while (await reader.ReadAsync(cancellationToken))
            {
                var dispatchId = Convert.ToInt64(reader["orderID"], CultureInfo.InvariantCulture);
                var lon = ReadNullableDouble(reader, "longitude") ?? ParseOptionalDouble(ValueAsString(reader["raw_longitude"]));
                var lat = ReadNullableDouble(reader, "latitude") ?? ParseOptionalDouble(ValueAsString(reader["raw_latitude"]));
                result[dispatchId].Add(new MobileOrderEmployeeResponse(
                    Convert.ToInt64(reader["assignment_id"], CultureInfo.InvariantCulture),
                    ReadNullableInt(reader, "employee_id"),
                    ReadNullableInt(reader, "employee_id"),
                    !reader.IsDBNull(reader.GetOrdinal("dropoff")) &&
                        Convert.ToBoolean(reader["dropoff"], CultureInfo.InvariantCulture),
                    ValueAsString(reader["employment_number"]),
                    ValueAsString(reader["name"]),
                    ValueAsString(reader["street"]),
                    ValueAsString(reader["area"]),
                    ValueAsString(reader["governorate"]),
                    lon,
                    lat));
            }
        }
        return result;
    }

    private static TmsMobileUser ReadTmsUser(SqlDataReader reader) =>
        new(
            reader.GetInt32(reader.GetOrdinal("ID")),
            reader.IsDBNull(reader.GetOrdinal("per")) ? 0 :
                Convert.ToInt32(reader["per"], CultureInfo.InvariantCulture),
            reader.IsDBNull(reader.GetOrdinal("Name")) ? string.Empty :
                reader.GetString(reader.GetOrdinal("Name")).Trim());

    private static int? ReadNullableInt(SqlDataReader reader, string column)
    {
        var ordinal = reader.GetOrdinal(column);
        return reader.IsDBNull(ordinal) ? null : Convert.ToInt32(reader.GetValue(ordinal), CultureInfo.InvariantCulture);
    }

    private static long? ReadNullableLong(SqlDataReader reader, string column)
    {
        var ordinal = reader.GetOrdinal(column);
        return reader.IsDBNull(ordinal) ? null : Convert.ToInt64(reader.GetValue(ordinal), CultureInfo.InvariantCulture);
    }

    private static double? ReadNullableDouble(SqlDataReader reader, string column)
    {
        var ordinal = reader.GetOrdinal(column);
        return reader.IsDBNull(ordinal) ? null : Convert.ToDouble(reader.GetValue(ordinal), CultureInfo.InvariantCulture);
    }

    private static double? ParseOptionalDouble(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
            return null;
        return double.TryParse(value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed)
            && double.IsFinite(parsed)
            ? parsed
            : null;
    }

    private static string? ValueAsString(object value) =>
        value is DBNull ? null : Convert.ToString(value, CultureInfo.InvariantCulture);

    private static string? FormatDateTime(DateTime? dateTime) =>
        dateTime?.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);

    private static string? FormatTime(object? value) => value switch
    {
        null or DBNull => null,
        TimeSpan time => time.ToString(@"hh\:mm", CultureInfo.InvariantCulture),
        DateTime dateTime => dateTime.ToString("HH:mm", CultureInfo.InvariantCulture),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) is { } text && text.Length >= 5
            ? text[..5]
            : Convert.ToString(value, CultureInfo.InvariantCulture)
    };

    private sealed record OrderRow(
        long Id,
        DateTime? DateTime,
        int? CreatedBy,
        string? Notes,
        object? StartTime,
        object? EndTime,
        object? PickupTime,
        int? StartKm,
        int? EndKm,
        int? DriverId,
        string? DriverName,
        string? CreatedByName,
        string? VehiclePlate)
    {
        public string? VehiclePlateDisplay => VehiclePlate;
    }
}
