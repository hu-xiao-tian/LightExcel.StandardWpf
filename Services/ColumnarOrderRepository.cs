using System.Diagnostics;
using System.Globalization;
using LightExcel.Models;
using LightExcel.StandardWpf.Models;
using Microsoft.Data.Sqlite;

namespace LightExcel.StandardWpf.Services;

/// <summary>
/// 真实 SQLite 数据库 → <see cref="ColumnarSheetTable"/> 自动列式加载仓储（支持三种接入模式对照）：
/// <list type="number">
/// <item><b>模型模板直读</b>：<see cref="ColumnarSheetTable.Load{TSchema}"/> / <see cref="ColumnarSheetTable.CreateFromReaderSchema{TSchema}"/>（零 POCO 实例化，自动 <c>snake_case↔PascalCase</c> 与 <c>[DisplayName]</c> 映射）。</item>
/// <item><b>无实体直读</b>：<see cref="ColumnarSheetTable.Load(System.Data.IDataReader, int, CancellationToken)"/> / <see cref="ColumnarSheetTable.CreateFromReaderSchema"/>（完全不建实体类，按 SQL 列名自动压缩）。</item>
/// <item><b>实体集合转列式</b>：先读取 <see cref="List{T}"/>（<see cref="CorrugatedOrder"/>）做强类型业务处理，再一行 <see cref="ColumnarSheetTable.From{T}"/> 压入列式表。</item>
/// </list>
/// </summary>
public sealed class ColumnarOrderRepository
{
    public enum ColumnarLoadMode
    {
        /// <summary>有实体模板直读（零 POCO 对象，自动映射属性名与类型）。</summary>
        TypedSchemaReader,

        /// <summary>无实体直读（无需实体类，直接按 SQL 列名建表与自动压缩）。</summary>
        SchemalessReader,

        /// <summary>实体集合转列式（先读成 List&lt;CorrugatedOrder&gt;，再一行 From 转列式常驻）。</summary>
        EntityListToColumnar
    }

    private const string TableName = "corrugated_order";

    public sealed record DbInfo(string Path, string FileName, double SizeMb, long TotalRows, long MinRowId, long MaxRowId)
    {
        public bool IsContiguousRowId => TotalRows > 0 && (MaxRowId - MinRowId + 1) == TotalRows;
    }

    public sealed record LoadResult(
        ColumnarSheetTable Table,
        int RowsLoaded,
        int ColumnCount,
        long ElapsedMs,
        int WorkerCount,
        long DatabaseTotalRows,
        ColumnarLoadMode Mode);

    public static DbInfo InspectDatabase(string databasePath)
    {
        var fi = new System.IO.FileInfo(databasePath);
        if (!fi.Exists) throw new System.IO.FileNotFoundException("找不到 SQLite 数据库文件。", databasePath);

        using var conn = new SqliteConnection(BuildReadOnlyConnectionString(databasePath));
        conn.Open();
        using var cmd = conn.CreateCommand();
        cmd.CommandText = $"SELECT COUNT(*), COALESCE(MIN(rowid), 0), COALESCE(MAX(rowid), 0) FROM \"{TableName}\"";
        using var reader = cmd.ExecuteReader();
        reader.Read();
        return new DbInfo(databasePath, fi.Name, fi.Length / (1024.0 * 1024.0), reader.GetInt64(0), reader.GetInt64(1), reader.GetInt64(2));
    }

    public static Task<LoadResult> LoadColumnarAsync(
        string databasePath,
        int columnCount,
        int maxRows,
        ColumnarLoadMode mode = ColumnarLoadMode.TypedSchemaReader,
        IProgress<(int Loaded, int Total)>? progress = null,
        CancellationToken cancellationToken = default)
    {
        if (columnCount < 1 || columnCount > CorrugatedOrder.ColumnCount)
            throw new ArgumentOutOfRangeException(nameof(columnCount));
        if (maxRows < 1)
            throw new ArgumentOutOfRangeException(nameof(maxRows));

        return Task.Run(() => LoadColumnarCore(databasePath, columnCount, maxRows, mode, progress, cancellationToken), cancellationToken);
    }

    private static LoadResult LoadColumnarCore(
        string databasePath,
        int columnCount,
        int maxRows,
        ColumnarLoadMode mode,
        IProgress<(int Loaded, int Total)>? progress,
        CancellationToken token)
    {
        var sw = Stopwatch.StartNew();
        var info = InspectDatabase(databasePath);
        int targetRows = (int)Math.Min(info.TotalRows, maxRows);

        // 模式 3：有实体集合（List<CorrugatedOrder>）先查出实体，再一行 From 转列式压缩表
        if (mode == ColumnarLoadMode.EntityListToColumnar)
        {
            var repo = new OrderRepository(databasePath, columnCount, targetRows);
            List<CorrugatedOrder> orders = repo.LoadAllAsync(token).GetAwaiter().GetResult();

            // 有实体类时，也可以直接在这里用熟悉的强类型对象做业务处理，例如：
            // foreach (var o in orders) { if (o.Flute == "BC") o.Flute = "特强BC"; }

            // 一行将 List<CorrugatedOrder> 压入自适应零 GC 列式表（orders 离开作用域即释放）
            ColumnarSheetTable fromListTable = ColumnarSheetTable.From(orders);
            progress?.Report((fromListTable.RowCount, targetRows));
            sw.Stop();
            return new LoadResult(fromListTable, fromListTable.RowCount, fromListTable.ColumnCount, sw.ElapsedMilliseconds, 1, info.TotalRows, mode);
        }

        string cs = BuildReadOnlyConnectionString(databasePath);

        // 从表结构动态获取前 N 列（零硬编码列名！）
        string selectList;
        using (var metaConn = new SqliteConnection(cs))
        {
            metaConn.Open();
            var cols = new List<string>(columnCount);
            using var pragma = metaConn.CreateCommand();
            pragma.CommandText = $"PRAGMA table_info(\"{TableName}\")";
            using var pr = pragma.ExecuteReader();
            while (pr.Read() && cols.Count < columnCount)
                cols.Add("\"" + pr.GetString(1).Replace("\"", "\"\"") + "\"");
            selectList = string.Join(", ", cols);
        }

        int workers = info.IsContiguousRowId && targetRows >= 100_000
            ? Math.Clamp(Environment.ProcessorCount, 2, 8)
            : 1;

        bool useTypedSchema = mode == ColumnarLoadMode.TypedSchemaReader;
        ColumnarSheetTable table;
        if (workers == 1 || targetRows == 0)
        {
            using var conn = OpenOptimizedReadOnlyConnection(cs);
            using var cmd = conn.CreateCommand();
            cmd.CommandText = $"SELECT {selectList} FROM \"{TableName}\" ORDER BY rowid LIMIT {targetRows}";
            using var reader = cmd.ExecuteReader();

            // 模式 1（有实体模板）：Load<CorrugatedOrder>(reader) — 零对象实例化，自动映射 PascalCase 与 [DisplayName]
            // 模式 2（无实体直读）：Load(reader)                  — 完全无需实体类，直接按 SQL 列名建表
            table = useTypedSchema
                ? ColumnarSheetTable.Load<CorrugatedOrder>(reader, targetRows, token)
                : ColumnarSheetTable.Load(reader, targetRows, token);
            targetRows = table.RowCount;
        }
        else
        {
            // 多连接并行模式：先用 0 行 schemaReader 一行建表，再多路并行调用 ReadRowFromReader
            using (var schemaConn = OpenOptimizedReadOnlyConnection(cs))
            using (var schemaCmd = schemaConn.CreateCommand())
            {
                schemaCmd.CommandText = $"SELECT {selectList} FROM \"{TableName}\" LIMIT 0";
                using var schemaReader = schemaCmd.ExecuteReader();
                table = useTypedSchema
                    ? ColumnarSheetTable.CreateFromReaderSchema<CorrugatedOrder>(schemaReader, targetRows)
                    : ColumnarSheetTable.CreateFromReaderSchema(schemaReader, targetRows);
            }

            table.ResizeRows(targetRows);
            int chunkSize = (targetRows + workers - 1) / workers;
            int loadedCounter = 0;

            Parallel.For(0, workers, new ParallelOptions { MaxDegreeOfParallelism = workers, CancellationToken = token }, w =>
            {
                int startRow = w * chunkSize;
                if (startRow >= targetRows) return;
                int count = Math.Min(chunkSize, targetRows - startRow);
                long loRowId = info.MinRowId + startRow;
                long hiRowId = loRowId + count - 1;

                using var conn = OpenOptimizedReadOnlyConnection(cs);
                using var cmd = conn.CreateCommand();
                cmd.CommandText = $"SELECT {selectList} FROM \"{TableName}\" WHERE rowid >= {loRowId} AND rowid <= {hiRowId} ORDER BY rowid";
                using var reader = cmd.ExecuteReader();

                int local = 0;
                int sinceReport = 0;
                const int reportBatch = 25_000;
                while (local < count && reader.Read())
                {
                    table.ReadRowFromReader(startRow + local, reader);
                    local++;
                    if (++sinceReport >= reportBatch)
                    {
                        token.ThrowIfCancellationRequested();
                        int total = Interlocked.Add(ref loadedCounter, sinceReport);
                        sinceReport = 0;
                        progress?.Report((total, targetRows));
                    }
                }

                if (sinceReport > 0)
                {
                    int total = Interlocked.Add(ref loadedCounter, sinceReport);
                    progress?.Report((total, targetRows));
                }
            });
            table.Compact(compactLoh: true);
        }

        if (workers == 1)
            table.Compact(compactLoh: true);
        SqliteConnection.ClearAllPools();

        progress?.Report((targetRows, targetRows));
        sw.Stop();
        return new LoadResult(table, targetRows, table.ColumnCount, sw.ElapsedMilliseconds, workers, info.TotalRows, mode);
    }

    /// <summary>
    /// 将列式表变更追踪器收集的增量修改（仅变动行、仅变动列，兼容有实体/无实体全部 3 种加载模式）单事务写回 SQLite 数据库。
    /// </summary>
    public static Task<int> SaveChangesAsync(
        string databasePath,
        ColumnarSheetTable table,
        SheetChangeSet changes,
        CancellationToken cancellationToken = default)
    {
        if (string.IsNullOrWhiteSpace(databasePath) || table is null || changes is null || !changes.HasChanges)
            return Task.FromResult(0);

        return Task.Run(() => SaveChangesCore(databasePath, table, changes, cancellationToken), cancellationToken);
    }

    private static int SaveChangesCore(
        string databasePath,
        ColumnarSheetTable table,
        SheetChangeSet changes,
        CancellationToken cancellationToken)
    {
        var writeConnStr = new SqliteConnectionStringBuilder
        {
            DataSource = databasePath,
            Mode = SqliteOpenMode.ReadWrite,
            Pooling = false
        }.ToString();

        using var conn = new SqliteConnection(writeConnStr);
        conn.Open();

        var dbColMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var dbColSchemas = new List<(string Name, string Type, bool NotNull, bool HasDefault)>();
        using (var pragma = conn.CreateCommand())
        {
            pragma.CommandText = $"PRAGMA table_info(\"{TableName}\")";
            using var reader = pragma.ExecuteReader();
            while (reader.Read())
            {
                string dbCol = reader.GetString(1);
                string dbType = reader.IsDBNull(2) ? string.Empty : reader.GetString(2);
                bool notNull = !reader.IsDBNull(3) && reader.GetInt32(3) != 0;
                bool hasDefault = !reader.IsDBNull(4);
                dbColMap[NormalizeIdentifier(dbCol)] = dbCol;
                dbColSchemas.Add((dbCol, dbType, notNull, hasDefault));
            }
        }

        if (!dbColMap.TryGetValue(NormalizeIdentifier(nameof(CorrugatedOrder.OrderNo)), out string? dbKeyCol))
            throw new InvalidOperationException("数据库表缺少订单号主键列。");

        string normalizedKeyName = NormalizeIdentifier(nameof(CorrugatedOrder.OrderNo));

        // 在列式表中定位主键列（同时兼容 OrderNo 与 order_no）
        int tableKeyCol = -1;
        for (int i = 0; i < table.ColumnNames.Count; i++)
        {
            if (string.Equals(NormalizeIdentifier(table.ColumnNames[i]), normalizedKeyName, StringComparison.OrdinalIgnoreCase))
            {
                tableKeyCol = i;
                break;
            }
        }
        if (tableKeyCol < 0) tableKeyCol = 0;

        int totalAffected = 0;
        using var tx = conn.BeginTransaction();

        // 0. 插入新增行（同时兼容强类型 CorrugatedOrder 与无实体 ColumnarSheetTable.RowRef）
        if (changes.Added.Count > 0)
        {
            var entityInsertCols = typeof(CorrugatedOrder)
                .GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance)
                .Where(p => p.CanRead && dbColMap.ContainsKey(NormalizeIdentifier(p.Name)))
                .Select(p => (Prop: p, DbCol: dbColMap[NormalizeIdentifier(p.Name)]))
                .ToArray();

            var tableColByNorm = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int c = 0; c < table.ColumnNames.Count; c++)
                tableColByNorm[NormalizeIdentifier(table.ColumnNames[c])] = c;

            foreach (object addedItem in changes.Added)
            {
                cancellationToken.ThrowIfCancellationRequested();
                using var cmd = conn.CreateCommand();
                cmd.Transaction = tx;

                if (addedItem is CorrugatedOrder order)
                {
                    if (string.IsNullOrWhiteSpace(order.OrderNo)) continue;
                    string colList = string.Join(", ", entityInsertCols.Select(c => $"\"{c.DbCol.Replace("\"", "\"\"")}\""));
                    string paramList = string.Join(", ", entityInsertCols.Select((_, i) => $"@p{i}"));
                    cmd.CommandText = $"INSERT INTO \"{TableName}\" ({colList}) VALUES ({paramList});";
                    for (int i = 0; i < entityInsertCols.Length; i++)
                        cmd.Parameters.AddWithValue($"@p{i}", ConvertToSqliteValue(entityInsertCols[i].Prop.GetValue(order)));
                    totalAffected += cmd.ExecuteNonQuery();
                }
                else if (addedItem is ColumnarSheetTable.RowRef rowRef && rowRef.IsValid)
                {
                    object? keyValue = table.GetValue(rowRef.RowIndex, tableKeyCol);
                    if (keyValue is null || string.IsNullOrWhiteSpace(keyValue.ToString())) continue;

                    var colNames = new List<string>();
                    var paramNames = new List<string>();
                    int pIndex = 0;
                    foreach (var schema in dbColSchemas)
                    {
                        string norm = NormalizeIdentifier(schema.Name);
                        if (tableColByNorm.TryGetValue(norm, out int tableCol))
                        {
                            string pName = $"@p{pIndex++}";
                            colNames.Add($"\"{schema.Name.Replace("\"", "\"\"")}\"");
                            paramNames.Add(pName);
                            cmd.Parameters.AddWithValue(pName, ConvertToSqliteValue(table.GetValue(rowRef.RowIndex, tableCol)));
                        }
                        else if (schema.NotNull && !schema.HasDefault)
                        {
                            string pName = $"@p{pIndex++}";
                            colNames.Add($"\"{schema.Name.Replace("\"", "\"\"")}\"");
                            paramNames.Add(pName);
                            cmd.Parameters.AddWithValue(pName, DefaultValueForSqliteType(schema.Type));
                        }
                    }

                    if (colNames.Count == 0) continue;
                    cmd.CommandText = $"INSERT INTO \"{TableName}\" ({string.Join(", ", colNames)}) VALUES ({string.Join(", ", paramNames)});";
                    totalAffected += cmd.ExecuteNonQuery();
                }
            }
        }

        // 1. 仅更新被修改行中实际改动的列
        foreach (var rowChange in changes.Modified)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (rowChange.SourceRowIndex < 0 || rowChange.SourceRowIndex >= table.RowCount || rowChange.ChangedFields.Count == 0)
                continue;

            object? keyValue = table.GetValue(rowChange.SourceRowIndex, tableKeyCol);
            if (keyValue is null || string.IsNullOrWhiteSpace(keyValue.ToString()))
                continue;

            using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            var setClauses = new List<string>(rowChange.ChangedFields.Count);
            int pIndex = 0;
            foreach (var field in rowChange.ChangedFields)
            {
                if (!dbColMap.TryGetValue(NormalizeIdentifier(field.ColumnName), out string? dbCol))
                    continue;
                string paramName = $"@p{pIndex++}";
                setClauses.Add($"\"{dbCol.Replace("\"", "\"\"")}\" = {paramName}");
                cmd.Parameters.AddWithValue(paramName, ConvertToSqliteValue(field.NewValue));
            }

            if (setClauses.Count == 0) continue;

            cmd.CommandText = $"UPDATE \"{TableName}\" SET {string.Join(", ", setClauses)} WHERE \"{dbKeyCol.Replace("\"", "\"\"")}\" = @key;";
            cmd.Parameters.AddWithValue("@key", keyValue);
            totalAffected += cmd.ExecuteNonQuery();
        }

        // 2. 删除被移除的记录（同时兼容强类型 CorrugatedOrder 与无实体字典快照）
        foreach (object deletedItem in changes.Deleted)
        {
            cancellationToken.ThrowIfCancellationRequested();
            object? keyValue = ExtractKeyValue(deletedItem, normalizedKeyName);
            if (keyValue is null || string.IsNullOrWhiteSpace(keyValue.ToString()))
                continue;

            using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = $"DELETE FROM \"{TableName}\" WHERE \"{dbKeyCol.Replace("\"", "\"\"")}\" = @key;";
            cmd.Parameters.AddWithValue("@key", keyValue);
            totalAffected += cmd.ExecuteNonQuery();
        }

        tx.Commit();
        return totalAffected;
    }

    private static object? ExtractKeyValue(object item, string normalizedKeyName)
    {
        if (item is CorrugatedOrder order)
            return order.OrderNo;
        if (item is IDictionary<string, object?> dict)
        {
            foreach (var kv in dict)
            {
                if (string.Equals(NormalizeIdentifier(kv.Key), normalizedKeyName, StringComparison.OrdinalIgnoreCase))
                    return kv.Value;
            }
        }
        return null;
    }

    private static object DefaultValueForSqliteType(string sqliteType)
    {
        string upper = sqliteType.ToUpperInvariant();
        if (upper.Contains("INT")) return 0;
        if (upper.Contains("REAL") || upper.Contains("FLOA") || upper.Contains("DOUB") || upper.Contains("NUM")) return 0.0;
        return string.Empty;
    }

    private static string NormalizeIdentifier(string name)
        => name.Replace("_", string.Empty);

    private static object ConvertToSqliteValue(object? value) => value switch
    {
        null or DBNull => DBNull.Value,
        DateTime dt => dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
        _ => value
    };

    private static string BuildReadOnlyConnectionString(string databasePath) =>
        new SqliteConnectionStringBuilder
        {
            DataSource = databasePath,
            Mode = SqliteOpenMode.ReadOnly,
            Cache = SqliteCacheMode.Private,
            Pooling = false
        }.ToString();

    private static SqliteConnection OpenOptimizedReadOnlyConnection(string connectionString)
    {
        var conn = new SqliteConnection(connectionString);
        conn.Open();
        using var pragma = conn.CreateCommand();
        // IPC-friendly: Pooling=false ensures mmap unmaps immediately when load finishes (zero lingering 1.4 GB WS),
        // while 256 MB mmap window during read preserves full parallel SQLite I/O speed on 4-core IPCs.
        pragma.CommandText = "PRAGMA mmap_size = 268435456; PRAGMA cache_size = -4000; PRAGMA temp_store = MEMORY;";
        pragma.ExecuteNonQuery();
        return conn;
    }
}
