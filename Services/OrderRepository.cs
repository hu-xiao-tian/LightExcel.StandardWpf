
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using LightExcel.Models;
using LightExcel.StandardWpf.Models;
using Microsoft.Data.Sqlite;

namespace LightExcel.StandardWpf.Services;

/// <summary>
/// SQLite 订单数据仓储。
///
/// 压力测试模式：
/// 1. 默认只读取数据库前 20 列；需要全字段时把 maxColumns 传 100。
/// 2. 不分页，行数上限由 maxRows 决定（默认 100 万行）。
/// 3. 一次性加载所选数据到内存。
/// 4. 不修改 CorrugatedOrder.cs。
/// 5. 使用后台线程避免阻塞 WPF UI。
/// </summary>
public sealed class OrderRepository
{
    private const string TableName = "corrugated_order";

    private readonly string _connectionString;
    private readonly int _maxColumns;
    private readonly int _maxRows;

    /// <param name="databasePath">SQLite 文件路径。</param>
    /// <param name="maxColumns">
    /// 读取前几列，1..100。取 100 时走 <see cref="CorrugatedOrder.FromReader"/> 全字段映射；
    /// 小于 100 时只映射前 20 个属性（原来的压测快路径）。
    /// </param>
    /// <param name="maxRows">SQL 的 LIMIT，最多加载多少行。</param>
    public OrderRepository(string databasePath, int maxColumns = 20, int maxRows = 1_000_000)
    {
        if (maxColumns is < 1 or > CorrugatedOrder.ColumnCount)
            throw new ArgumentOutOfRangeException(
                nameof(maxColumns), maxColumns,
                $"列数必须在 1..{CorrugatedOrder.ColumnCount} 之间。");

        if (maxRows < 1)
            throw new ArgumentOutOfRangeException(nameof(maxRows), maxRows, "行数上限必须大于 0。");

        _connectionString = new SqliteConnectionStringBuilder
        {
            DataSource = databasePath,
            Mode = SqliteOpenMode.ReadOnly
        }.ToString();

        _maxColumns = maxColumns;
        _maxRows = maxRows;

        DatabasePath = databasePath;
    }

    /// <summary>数据库文件路径，界面上用于提示当前数据源。</summary>
    public string DatabasePath { get; }

    /// <summary>
    /// 最近一次成功加载的记录数量。
    /// </summary>
    public int Count { get; private set; }

    /// <summary>
    /// 后台线程加载全部订单。
    /// </summary>
    public Task<List<CorrugatedOrder>> LoadAllAsync(
        CancellationToken cancellationToken = default)
    {
        return Task.Run(
            () => LoadAll(cancellationToken),
            cancellationToken);
    }

    /// <summary>
    /// 读取前 <see cref="_maxColumns"/> 列，最多 <see cref="_maxRows"/> 行。
    /// </summary>
    private List<CorrugatedOrder> LoadAll(
        CancellationToken cancellationToken)
    {
        var orders = new List<CorrugatedOrder>(Math.Min(_maxRows, 100_000));

        using var connection =
            new SqliteConnection(_connectionString);

        connection.Open();

        // 第一步：获取数据库实际字段名。
        var columns = new List<string>(_maxColumns);

        using (var schemaCommand = connection.CreateCommand())
        {
            schemaCommand.CommandText =
                $"PRAGMA table_info(\"{TableName}\")";

            using var schemaReader =
                schemaCommand.ExecuteReader();

            while (schemaReader.Read() &&
                   columns.Count < _maxColumns)
            {
                cancellationToken.ThrowIfCancellationRequested();

                columns.Add(schemaReader.GetString(1));
            }
        }

        if (columns.Count < _maxColumns)
        {
            throw new InvalidOperationException(
                $"数据库字段数量不足{_maxColumns}列，实际只有{columns.Count}列。");
        }

        // 第二步：构建 SQL。
        string columnNames = string.Join(", ",
            columns.ConvertAll(name =>
                "\"" + name.Replace("\"", "\"\"") + "\""));

        using var command = connection.CreateCommand();

        command.CommandText =
      $"SELECT {columnNames} " +
      $"FROM \"{TableName}\" ORDER BY rowid LIMIT {_maxRows}";

        // 第三步：查询全部记录。
        using var reader = command.ExecuteReader();

        if (reader.FieldCount != columns.Count)
        {
            throw new InvalidOperationException(
                $"查询列数错误：期望{columns.Count}列，实际{reader.FieldCount}列。");
        }

        // 全字段模式：100 列按位置直接映射到模型（FromReader 内部按 0..99 取值）。
        if (columns.Count == CorrugatedOrder.ColumnCount)
        {
            while (reader.Read())
            {
                cancellationToken.ThrowIfCancellationRequested();
                orders.Add(CorrugatedOrder.FromReader(reader));
            }

            Count = orders.Count;
            return orders;
        }

        // Only this load owns the lookup. The resulting orders share matching
        // text, and the lookup itself can be collected after loading.
        const int maximumSharedValues = 4096;
        var sharedText = new HashSet<string>(StringComparer.Ordinal);
        string ReadSharedText(int column)
        {
            if (reader.IsDBNull(column)) return string.Empty;
            string value = reader.GetString(column);
            if (value.Length is 0 or > 256) return value;
            if (sharedText.TryGetValue(value, out var existing)) return existing;
            if (sharedText.Count < maximumSharedValues) sharedText.Add(value);
            return value;
        }

        // 第四步：逐行转换成 CorrugatedOrder。
        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();

            // 只映射前20列，不再调用原来的FromReader。
            var order = new CorrugatedOrder
            {
                OrderNo = reader.IsDBNull(0) ? "" : reader.GetString(0),

                OrderDate = reader.IsDBNull(1)
                    ? default
                    : DateTime.Parse(reader.GetString(1)),

                CustCode = ReadSharedText(2),
                CustName = ReadSharedText(3),
                Industry = ReadSharedText(4),

                DeliveryDate = reader.IsDBNull(5)
                    ? default
                    : DateTime.Parse(reader.GetString(5)),

                OrderStatus = ReadSharedText(6),
                Salesman = ReadSharedText(7),
                Plant = ReadSharedText(8),
                Priority = ReadSharedText(9),
                Product = ReadSharedText(10),
                BoxType = ReadSharedText(11),

                Layers = reader.IsDBNull(12) ? 0 : reader.GetInt32(12),
                Flute = ReadSharedText(13),

                BoxL = reader.IsDBNull(14) ? 0 : reader.GetInt32(14),
                BoxW = reader.IsDBNull(15) ? 0 : reader.GetInt32(15),
                BoxH = reader.IsDBNull(16) ? 0 : reader.GetInt32(16),

                BoardThickness = reader.IsDBNull(17)
                    ? 0
                    : reader.GetDouble(17),

                DevelopL = reader.IsDBNull(18) ? 0 : reader.GetInt32(18),
                DevelopW = reader.IsDBNull(19) ? 0 : reader.GetInt32(19)
            };

            orders.Add(order);
        }

        Count = orders.Count;

        return orders;
    }

    /// <summary>
    /// 将表格变更追踪器收集的增量修改（仅变动行、仅变动列）通过单事务精准写回 SQLite 数据库。
    /// </summary>
    public Task<int> SaveChangesAsync(
        SheetChangeSet<CorrugatedOrder> changes,
        CancellationToken cancellationToken = default)
    {
        if (changes is null || !changes.HasChanges)
            return Task.FromResult(0);

        return Task.Run(() => SaveChanges(changes, cancellationToken), cancellationToken);
    }

    private int SaveChanges(SheetChangeSet<CorrugatedOrder> changes, CancellationToken cancellationToken)
    {
        var writeConnStr = new SqliteConnectionStringBuilder
        {
            DataSource = DatabasePath,
            Mode = SqliteOpenMode.ReadWrite
        }.ToString();

        using var connection = new SqliteConnection(writeConnStr);
        connection.Open();

        // 从表结构构建白名单：属性名（忽略大小写与下划线）→ 真实数据库列名，避免硬编码与 SQL 注入。
        var colMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        using (var schemaCmd = connection.CreateCommand())
        {
            schemaCmd.CommandText = $"PRAGMA table_info(\"{TableName}\")";
            using var reader = schemaCmd.ExecuteReader();
            while (reader.Read())
            {
                string dbCol = reader.GetString(1);
                colMap[NormalizeIdentifier(dbCol)] = dbCol;
            }
        }

        if (!colMap.TryGetValue(NormalizeIdentifier(nameof(CorrugatedOrder.OrderNo)), out string? keyCol))
            throw new InvalidOperationException("数据库表缺少订单号主键列。");

        int totalAffected = 0;
        using var tx = connection.BeginTransaction();

        // 0. 插入新增的记录（按表结构白名单自动映射全部匹配字段）
        if (changes.Added.Count > 0)
        {
            var insertCols = typeof(CorrugatedOrder)
                .GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance)
                .Where(p => p.CanRead && colMap.ContainsKey(NormalizeIdentifier(p.Name)))
                .Select(p => (Prop: p, DbCol: colMap[NormalizeIdentifier(p.Name)]))
                .ToArray();

            string colListSql = string.Join(", ", insertCols.Select(c => $"\"{c.DbCol.Replace("\"", "\"\"")}\""));
            string paramListSql = string.Join(", ", insertCols.Select((_, i) => $"@p{i}"));
            string insertSql = $"INSERT INTO \"{TableName}\" ({colListSql}) VALUES ({paramListSql});";

            foreach (var added in changes.Added)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(added.OrderNo)) continue;

                using var cmd = connection.CreateCommand();
                cmd.Transaction = tx;
                cmd.CommandText = insertSql;
                for (int i = 0; i < insertCols.Length; i++)
                    cmd.Parameters.AddWithValue($"@p{i}", ConvertToSqliteValue(insertCols[i].Prop.GetValue(added)));
                totalAffected += cmd.ExecuteNonQuery();
            }
        }

        // 1. 仅更新被修改行中实际改动的字段
        foreach (var rowChange in changes.Modified)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(rowChange.Item.OrderNo) || rowChange.ChangedFields.Count == 0)
                continue;

            using var cmd = connection.CreateCommand();
            cmd.Transaction = tx;

            var setClauses = new List<string>(rowChange.ChangedFields.Count);
            int pIndex = 0;
            foreach (var field in rowChange.ChangedFields)
            {
                if (!colMap.TryGetValue(NormalizeIdentifier(field.ColumnName), out string? dbCol))
                    continue;
                string paramName = $"@p{pIndex++}";
                setClauses.Add($"\"{dbCol.Replace("\"", "\"\"")}\" = {paramName}");
                cmd.Parameters.AddWithValue(paramName, ConvertToSqliteValue(field.NewValue));
            }

            if (setClauses.Count == 0) continue;

            cmd.CommandText = $"UPDATE \"{TableName}\" SET {string.Join(", ", setClauses)} WHERE \"{keyCol.Replace("\"", "\"\"")}\" = @key;";
            cmd.Parameters.AddWithValue("@key", rowChange.Item.OrderNo);
            totalAffected += cmd.ExecuteNonQuery();
        }

        // 2. 删除被移除的记录
        foreach (var deleted in changes.Deleted)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(deleted.OrderNo)) continue;

            using var cmd = connection.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = $"DELETE FROM \"{TableName}\" WHERE \"{keyCol.Replace("\"", "\"\"")}\" = @key;";
            cmd.Parameters.AddWithValue("@key", deleted.OrderNo);
            totalAffected += cmd.ExecuteNonQuery();
        }

        tx.Commit();
        return totalAffected;
    }

    private static string NormalizeIdentifier(string name)
        => name.Replace("_", string.Empty);

    private static object ConvertToSqliteValue(object? value) => value switch
    {
        null or DBNull => DBNull.Value,
        DateTime dt => dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        _ => value
    };
}
