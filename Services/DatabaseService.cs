using FreeSql;
using FreeSql.Aop;
using NLog;
using ORT一键报告.Models;
using ORT一键报告.Utils;
using System;
using System.Data.SQLite;
using System.IO;
using System.Threading;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 全局数据库服务（SQLite + FreeSql）。
    /// 数据库文件、附件（OleFiles）、配图（PlanImages）统一放在**数据文件夹**里
    /// （见「设置 → 数据文件夹」；可以是本地目录，也可以是 \\服务器\共享 这类远程文件夹，
    /// 多台电脑指向同一个文件夹即可共用同一套数据）。
    /// 考虑最大并发 10 人次以内：本地目录用 WAL + 连接池；网络文件夹用回滚日志 +
    /// 较长的忙等待（SQLite 的 WAL 依赖共享内存，在 SMB 共享上不可用）。
    /// </summary>
    public class DatabaseService : IDisposable
    {
        private readonly Logger _logger = LogManager.GetCurrentClassLogger();

        /// <summary>
        /// 设置里配置的数据文件夹（可能是 UNC 路径；实际使用的见 <see cref="DataDir"/>）
        /// </summary>
        public string ConfiguredDataFolder { get; private set; }

        /// <summary>
        /// 设置里配置的数据库文件夹（可能是 UNC 路径；实际使用的见 <see cref="DatabaseDir"/>）。
        /// 未单独配置时与数据文件夹相同。
        /// </summary>
        public string ConfiguredDatabaseFolder { get; private set; }

        /// <summary>
        /// 数据根目录（实际使用：UNC 路径会被映射成网络驱动器后的盘符路径）
        /// </summary>
        public string DataDir { get; private set; }

        /// <summary>
        /// 数据库所在目录（实际使用：UNC 路径会被映射成网络驱动器后的盘符路径）。
        /// 安装程序可以单独配置数据库目录；未配置时与 <see cref="DataDir"/> 相同。
        /// </summary>
        public string DatabaseDir { get; private set; }

        /// <summary>
        /// 数据库文件完整路径
        /// </summary>
        public string DbPath { get; private set; }

        /// <summary>
        /// 附件（OLE提取文件/上传的SN文件）目录
        /// </summary>
        public string OleDir { get; private set; }

        /// <summary>
        /// 计划索引抽出的测试项目配图目录（随数据库一起走，多客户端共用）
        /// </summary>
        public string PlanImagesDir { get; private set; }

        /// <summary>
        /// 数据库所在目录是否在网络上（UNC 或映射的网络驱动器）
        /// </summary>
        public bool IsNetworkFolder { get; private set; }

        /// <summary>
        /// FreeSql 实例（还原替换数据库文件期间会等待；还原失败后会自动重新连回原数据库）
        /// </summary>
        public IFreeSql FreeSql
        {
            get
            {
                lock (_freeSqlGate)
                {
                    // 正在还原替换库文件：其它线程暂时等待，避免又打开旧库把文件占住
                    while (_maintenance && !_disposed)
                    {
                        Monitor.Wait(_freeSqlGate);
                    }
                    if (_disposed)
                    {
                        throw new ObjectDisposedException(nameof(DatabaseService), "数据库连接已释放");
                    }
                    if (_restoredPendingRestart)
                    {
                        throw new InvalidOperationException("数据库已还原，程序即将退出，请重新打开程序后再操作");
                    }
                    if (_recoveryNeeded)
                    {
                        RecoverLocked(null);
                    }
                    if (_freeSql == null && !ReopenLocked("数据库连接为空，按需重新打开"))
                    {
                        throw new InvalidOperationException("数据库连接不可用，请检查数据库文件是否可访问后重启程序。");
                    }
                    return _freeSql;
                }
            }
        }

        private IFreeSql _freeSql;
        private readonly object _freeSqlGate = new();
        private volatile bool _recoveryNeeded;
        private volatile bool _disposed;

        /// <summary>正在替换数据库文件（还原）：期间禁止其它线程再获取连接</summary>
        private volatile bool _maintenance;

        /// <summary>数据库已被还原替换，必须重启程序后才能继续使用</summary>
        private volatile bool _restoredPendingRestart;
        private int _recoveryCount;

        /// <summary>本次运行期间自动从 SQLite I/O 错误恢复连接池的次数（诊断用）</summary>
        public int RecoveryCount => _recoveryCount;

        /// <summary>
        /// 是否已回退到程序目录下的默认 Data 文件夹（配置路径启动失败时才会为 true，仅本次运行生效）
        /// </summary>
        public bool IsUsingFallbackDataFolder { get; private set; }

        /// <summary>
        /// 每条 SQLite 连接都要带的忙等待毫秒数：网络共享上多台电脑同时读写时，
        /// 后到的连接先排队等待，而不是立刻抛 database is locked。
        /// 必须写在连接字符串里——只执行一次 PRAGMA busy_timeout 只对当时那一条连接有效，
        /// 连接池里新开出来的连接、以及启动时的首次验证都不受它保护。
        /// </summary>
        public const int SqliteBusyTimeoutMs = 30000;

        /// <summary>拼 SQLite 连接字符串（测试可见）</summary>
        internal static string BuildConnectionString(string dbPath, bool isNetworkFolder)
        {
            return $"Data Source={dbPath};Pooling=true;Min Pool Size=1;Max Pool Size=10;Default Timeout=60;BusyTimeout={SqliteBusyTimeoutMs}";
        }

        /// <summary>
        /// 回退到默认数据文件夹的原因（即配置路径初始化失败时抛出的错误信息，未回退时为 null）
        /// </summary>
        public string FallbackReason { get; private set; }

        /// <summary>
        /// 程序目录下的默认数据文件夹（本机设置未配置或配置路径启动失败时使用）
        /// </summary>
        public static string DefaultDataFolder => Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Data");

        public DatabaseService()
        {
            // 数据文件夹可在设置中修改（保存在程序目录的本机设置文件里，重启生效）
            string configured = AppSettingsService.ResolveDataFolder();
            string configuredDatabase = AppSettingsService.ResolveDatabaseFolder();
            ConfiguredDataFolder = configured;
            ConfiguredDatabaseFolder = configuredDatabase;

            try
            {
                InitializeDataFolder(configured, configuredDatabase);
            }
            catch (DataFolderUnavailableException ex)
            {
                // 配置路径启动失败：若配置值就是默认 Data，直接抛（避免死循环重试）；
                // 否则释放首次尝试可能已建立的 FreeSql 连接，改用程序目录下的默认 Data 重试一次。
                // 回退只对本次运行生效，不写回 local_settings.json——网络共享临时不可达时不应把用户配置清掉。
                DisposeFreeSqlQuietly();
                string normalizedConfigured = FolderUtil.Normalize(configured);
                string normalizedConfiguredDatabase = FolderUtil.Normalize(configuredDatabase);
                string normalizedDefault = FolderUtil.Normalize(DefaultDataFolder);
                if (string.Equals(normalizedConfigured, normalizedDefault, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(normalizedConfiguredDatabase, normalizedDefault, StringComparison.OrdinalIgnoreCase))
                {
                    throw;
                }
                _logger.Warn(ex, $"数据文件夹「{configured}」/ 数据库文件夹「{configuredDatabase}」启动失败，回退到默认数据文件夹「{DefaultDataFolder}」");
                IsUsingFallbackDataFolder = true;
                FallbackReason = ex.Message;
                InitializeDataFolder(DefaultDataFolder, DefaultDataFolder);
            }
        }

        /// <summary>
        /// 按指定文件夹初始化数据目录与 FreeSql 实例；失败时抛出 <see cref="DataFolderUnavailableException"/>。
        /// </summary>
        private void InitializeDataFolder(string folder, string databaseFolder)
        {
            _recoveryNeeded = false;
            // SQLite 打不开 UNC 路径的库文件（unable to open database file），
            // 所以填 UNC 时先自动映射成网络驱动器，再用盘符路径访问
            DataDir = ResolveMappedFolder(folder, "数据文件夹", "DataFolder");
            if (!FolderUtil.TryPrepare(DataDir, out string error))
            {
                throw new DataFolderUnavailableException(
                    $"数据文件夹不可用：{error}{Environment.NewLine}{Environment.NewLine}" +
                    "请检查该文件夹是否存在、是否有读写权限（网络共享请确认能访问），" +
                    $"或修改程序目录下 Data\\local_settings.json 里的 DataFolder（当前值：{folder}）。");
            }

            string normalizedData = FolderUtil.Normalize(folder);
            string normalizedDatabase = FolderUtil.Normalize(databaseFolder);
            if (!string.IsNullOrWhiteSpace(normalizedData)
                && string.Equals(normalizedData, normalizedDatabase, StringComparison.OrdinalIgnoreCase))
            {
                DatabaseDir = DataDir;
            }
            else
            {
                DatabaseDir = ResolveMappedFolder(databaseFolder, "数据库文件夹", "DatabaseFolder");
            }
            if (!FolderUtil.TryPrepare(DatabaseDir, out string databaseError))
            {
                throw new DataFolderUnavailableException(
                    $"数据库文件夹不可用：{databaseError}{Environment.NewLine}{Environment.NewLine}" +
                    "请检查该文件夹是否存在、是否有读写权限（网络共享请确认能访问），" +
                    $"或重新运行安装程序，或修改程序目录下 Data\\local_settings.json 里的 DatabaseFolder（当前值：{databaseFolder}）。");
            }
            IsNetworkFolder = FolderUtil.IsNetworkPath(DatabaseDir);
            DbPath = Path.Combine(DatabaseDir, "ort_plans.db");
            OleDir = Path.Combine(DataDir, "OleFiles");
            PlanImagesDir = Path.Combine(DataDir, "PlanImages");
            Directory.CreateDirectory(OleDir);
            Directory.CreateDirectory(PlanImagesDir);

            // 网络共享上的库不能是 WAL 模式（SQLite 的 WAL 依赖共享内存，SMB 上打不开），
            // 打开之前先把它转成回滚日志模式；否则会一路报 unable to open database file
            if (IsNetworkFolder)
            {
                EnsureRollbackJournalForNetworkFolder();
            }

            _freeSql = CreateFreeSql();

            // 确认真的打得开：打不开就明确报错（否则界面能起来但每次操作都失败，只留下 "unable to open database file"）
            VerifyOpenable();
            ConfigureJournal(FreeSql);
            try
            {
                // 管理员配置的 SAP和BAP 读写共用账号保存在共享数据库里；启动时确保这张表存在
                FreeSql.CodeFirst.SyncStructure<SapAdminCredentialRow>();
            }
            catch (Exception ex)
            {
                _logger.Warn($"同步 SAP和BAP 共用账号表失败（保存时会再尝试）：{ex.Message}");
            }
            MigrateLegacyPlansToRequisitions();
            BackfillRequisitionDisposition();
            MigrateReportStatusText();
            _logger.Info($"数据库初始化完成: {DbPath}（数据文件夹: {DataDir}，数据库文件夹: {DatabaseDir}{(IsNetworkFolder ? "，网络共享" : "")}，日志模式: {CurrentJournalMode() ?? "未知"}{(IsUsingFallbackDataFolder ? "，已回退到默认目录" : "")}）");
        }

        /// <summary>UNC 路径先映射成网络盘再交给 SQLite；本地路径原样返回。</summary>
        private static string ResolveMappedFolder(string folder, string label, string settingName)
        {
            if (!NetworkDriveMapper.IsUncPath(folder))
            {
                return folder;
            }
            if (NetworkDriveMapper.TryMap(folder, out string mappedFolder, out string mapError))
            {
                return mappedFolder;
            }
            throw new DataFolderUnavailableException(
                $"{label}是网络路径（{folder}），SQLite 不能直接使用 UNC 路径，" +
                $"自动映射为网络驱动器也失败了：{mapError}{Environment.NewLine}{Environment.NewLine}" +
                "请先手工把共享映射成盘符，例如在命令行执行：" + Environment.NewLine +
                "    net use Z: \\\\服务器\\共享 /persistent:yes" + Environment.NewLine +
                $"然后重新运行安装程序，或修改程序目录下 Data\\local_settings.json 里的 {settingName}（当前值：{folder}）后重启。");
        }

        /// <summary>
        /// 释放首次尝试建立的 FreeSql 连接（回退前调用，避免遗留未释放的连接池）
        /// </summary>
        private void DisposeFreeSqlQuietly()
        {
            if (_freeSql == null)
            {
                return;
            }
            try
            {
                _freeSql.Dispose();
            }
            catch (Exception ex)
            {
                _logger.Warn($"释放回退前的数据库连接失败: {ex.Message}");
            }
            finally
            {
                // 只 Dispose FreeSql 不会关闭连接池里已打开的物理连接（网络库上会一直占着文件句柄，
                // 失败的首次尝试反而把原来的库锁住）；必须把 SQLite 连接池一起清掉
                try { SQLiteConnection.ClearAllPools(); } catch { }
                _freeSql = null;
                _recoveryNeeded = false;
            }
        }

        /// <summary>
        /// 网络共享上的库若是 WAL 模式，就地转成回滚日志模式（本地临时目录转换后写回）
        /// </summary>
        private void EnsureRollbackJournalForNetworkFolder()
        {
            try
            {
                if (!File.Exists(DbPath) || !SqliteFileUtil.IsWalFile(DbPath))
                {
                    return;
                }
                _logger.Warn($"数据库处于 WAL 模式，网络共享上无法打开，正在转换为回滚日志模式: {DbPath}");
                if (SqliteFileUtil.TryConvertToRollbackInPlace(DbPath, out string convertError))
                {
                    _logger.Info("已转换为回滚日志模式（DELETE）");
                }
                else
                {
                    _logger.Error($"转换为回滚日志模式失败: {convertError}");
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"检查/转换数据库日志模式失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 数据库打不开时给出带诊断信息的错误（路径、是否网络共享、是否 WAL、SQLite 原始错误）
        /// </summary>
        private void VerifyOpenable()
        {
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    FreeSql.Ado.ExecuteScalar("SELECT COUNT(*) FROM sqlite_master;");
                    return;
                }
                catch (Exception ex) when (attempt == 0 && IsRecoverableSqliteError(ex))
                {
                    // 启动时第一次打开如果撞上失效的池内句柄/I/O 错误，清池重开再试一次；
                    // database is locked 不在这里重试：连接字符串已有 30 秒忙等待，再失败说明别的电脑长时间占着写锁，
                    // 继续无限等只会让用户以为程序卡死。
                    _logger.Warn($"启动检查数据库遇到 I/O 错误，清理连接池后重试一次: {ex.Message}");
                    DisposeFreeSqlQuietly();
                    try { SQLiteConnection.ClearAllPools(); } catch { }
                    _freeSql = CreateFreeSql();
                }
                catch (Exception ex)
                {
                    string wal = SqliteFileUtil.IsWalFile(DbPath) ? "是" : "否";
                    bool locked = IsLockedSqliteError(ex);
                    throw new DataFolderUnavailableException(
                        $"数据文件夹里的数据库打不开：{ex.Message}{Environment.NewLine}{Environment.NewLine}" +
                        $"数据库文件：{DbPath}{Environment.NewLine}" +
                        $"网络共享：{(IsNetworkFolder ? "是" : "否")}；WAL 模式：{wal}{Environment.NewLine}{Environment.NewLine}" +
                        (locked
                            ? "数据库正被其它程序或其它电脑上的旧窗口占用：程序已经排队等待了 30 秒仍拿不到写锁。"
                              + "请先关闭其它电脑上的旧程序窗口（或稍等它写完）后再打开本程序；" + Environment.NewLine
                            : "常见原因：库放在网络共享上且处于 WAL 模式（SQLite 的 WAL 依赖共享内存，共享文件夹上不可用）、" +
                              "文件被别的程序独占、没有读写权限，或文件损坏。可确认该文件能否打开、") +
                        "旁边是否有残留的 ort_plans.db-journal / ort_plans.db-wal；" +
                        "若残留日志被已断线的旧客户端锁住，需要让 IT 确认没有旧窗口占用后再重试。");
                }
            }
        }

        private IFreeSql CreateFreeSql()
        {
            // BusyTimeout 必须写在连接字符串里，池里每条连接（包括启动验证）才都有忙等待
            string connStr = BuildConnectionString(DbPath, IsNetworkFolder);
            IFreeSql fsql = new FreeSqlBuilder()
                .UseConnectionString(DataType.Sqlite, connStr)
                .UseAutoSyncStructure(true) // 首次运行自动建表/同步结构
                .Build();
            fsql.Aop.CommandAfter += (s, e) => OnCommandAfter(fsql, e);
            return fsql;
        }

        /// <summary>
        /// 数据库命令结束时检查是否有 SQLite I/O 错误。
        /// 网络共享偶发中断、写一半断线或连接池里留着失效句柄时，SQLite 会留下「热回滚日志」；
        /// 之后所有命令都只报 disk I/O error / unable to open database file。
        /// 这时不把坏连接继续留在池子里：先标记，由下一次访问或上传重试统一清理连接池并重新打开，
        /// 新连接会自动回滚热日志（数据不会丢）。
        /// </summary>
        private void OnCommandAfter(IFreeSql source, CommandAfterEventArgs e)
        {
            Exception error = e?.Exception;
            if (error == null || !IsRecoverableSqliteError(error))
            {
                return;
            }
            bool first = false;
            lock (_freeSqlGate)
            {
                // 已经换过新实例后，旧句柄再报错不能又把新连接重置掉
                if (!ReferenceEquals(source, _freeSql))
                {
                    return;
                }
                first = !_recoveryNeeded;
                _recoveryNeeded = true;
            }
            if (first)
            {
                _logger.Warn($"数据库命令遇到 I/O 错误：{error.Message}；将自动清理连接池并重新打开数据库");
            }
        }

        /// <summary>
        /// 是否是可以通过「清理连接池 + 重新打开」恢复的 SQLite I/O 错误。
        /// 只认 IOERR(10) / CANTOPEN(14) 及对应提示；database is locked、数据库损坏等不在此列。
        /// </summary>
        public static bool IsRecoverableSqliteError(Exception ex)
        {
            for (Exception cur = ex; cur != null; cur = cur.InnerException)
            {
                if (cur is SQLiteException sqlite)
                {
                    int code = ((int)sqlite.ErrorCode) & 0xFF;
                    if (code == 10 || code == 14)
                    {
                        return true;
                    }
                }
                string msg = cur.Message ?? "";
                if (msg.IndexOf("disk image is malformed", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("SQLITE_CORRUPT", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return false;
                }
                if (msg.IndexOf("disk I/O error", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("unable to open database file", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("SQLITE_IOERR", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("SQLITE_CANTOPEN", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>是否是锁等待超时类错误（database is locked / SQLITE_BUSY / SQLITE_LOCKED）</summary>
        public static bool IsLockedSqliteError(Exception ex)
        {
            for (Exception cur = ex; cur != null; cur = cur.InnerException)
            {
                if (cur is SQLiteException sqlite)
                {
                    int code = ((int)sqlite.ErrorCode) & 0xFF;
                    if (code == 5 || code == 6)
                    {
                        return true;
                    }
                }
                string msg = cur.Message ?? "";
                if (msg.IndexOf("database is locked", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("database table is locked", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("SQLITE_BUSY", StringComparison.OrdinalIgnoreCase) >= 0
                    || msg.IndexOf("SQLITE_LOCKED", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// 立即从 SQLite I/O 错误恢复：释放旧 FreeSql 与全部 SQLite 连接池句柄，再重新打开数据库
        /// （新连接会自动回滚上次失败留下的热回滚日志，然后恢复默认 PRAGMA 设置）。
        /// 自动上传在遇到这类错误时会调用它并重试一次；一般操作在下一次访问数据库时也会自动恢复。
        /// </summary>
        public bool TryRecoverFromIoError(string reason = null)
        {
            if (_disposed)
            {
                return false;
            }
            lock (_freeSqlGate)
            {
                // 正在替换库文件（还原）时不能在旁边新建连接，否则可能打开/占用正在被替换的文件
                if (_maintenance)
                {
                    return false;
                }
                _recoveryNeeded = true;
                return RecoverLocked(reason);
            }
        }

        private void RecoverIfNeeded(string reason)
        {
            lock (_freeSqlGate)
            {
                if (!_recoveryNeeded || _disposed)
                {
                    return;
                }
                RecoverLocked(reason);
            }
        }

        /// <summary>
        /// 调用方必须持有 _freeSqlGate：按当前 DbPath 重新建立连接并校验可打开。
        /// 用于还原替换失败/替换完成后恢复连接，避免 FreeSql 为空导致后续操作报空引用。
        /// </summary>
        private bool ReopenLocked(string reason)
        {
            if (_disposed)
            {
                return false;
            }
            IFreeSql fresh = null;
            try
            {
                fresh = CreateFreeSql();
                fresh.Ado.ExecuteScalar("SELECT COUNT(*) FROM sqlite_master;");
                _freeSql = fresh;
                fresh = null;
                _recoveryNeeded = false;
                ConfigureJournal(_freeSql);
                // 注意：这里仍处于还原的维护状态（_maintenance=true），必须直接使用刚建好的连接，
                // 不能走 FreeSql 属性——它会在维护期间等待维护结束（同一线程等待自己 -> 死锁）。
                _logger.Info($"数据库连接已重新打开（{reason}），日志模式: {CurrentJournalMode(_freeSql) ?? "未知"}");
                return true;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"重新打开数据库连接失败（{reason}）：{ex.Message}");
                try
                {
                    fresh?.Dispose();
                }
                catch
                {
                }
                try
                {
                    SQLiteConnection.ClearAllPools();
                }
                catch
                {
                }
                _recoveryNeeded = true;
                return false;
            }
        }

        /// <summary>调用方必须持有 _freeSqlGate</summary>
        private bool RecoverLocked(string reason)
        {
            if (_disposed)
            {
                return false;
            }
            _recoveryNeeded = false;
            string why = string.IsNullOrWhiteSpace(reason) ? "连接池里可能是失效句柄或上一次写入被中断" : reason;
            _logger.Warn($"正在自动恢复数据库连接（{why}）：{DbPath}");
            IFreeSql old = _freeSql;
            try
            {
                old?.Dispose();
            }
            catch (Exception ex)
            {
                _logger.Warn($"释放旧数据库连接时出错（继续清理连接池）：{ex.Message}");
            }
            try
            {
                SQLiteConnection.ClearAllPools();
            }
            catch (Exception ex)
            {
                _logger.Warn($"清理 SQLite 连接池失败：{ex.Message}");
            }
            try
            {
                // 新连接一打开，SQLite 就会自动把上次未完成写入留下的热回滚日志回滚掉
                IFreeSql fresh = CreateFreeSql();
                _freeSql = fresh;
                fresh.Ado.ExecuteScalar("SELECT COUNT(*) FROM sqlite_master;");
                ConfigureJournal(fresh);
                _recoveryCount++;
                _logger.Info($"数据库连接已自动恢复（本次运行累计恢复 {_recoveryCount} 次），当前日志模式: {CurrentJournalMode(fresh) ?? "未知"}");
                return true;
            }
            catch (Exception ex)
            {
                _recoveryNeeded = true;
                _logger.Error(ex, $"数据库连接自动恢复失败（下次访问会再试）：{ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 当前日志模式（诊断用）
        /// </summary>
        private string CurrentJournalMode(IFreeSql fsql = null)
        {
            try
            {
                fsql ??= FreeSql;
                return fsql.Ado.ExecuteScalar("PRAGMA journal_mode;") as string;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 日志模式与并发等待：
        /// - 本地目录：WAL（读写并发好，崩溃恢复快）；
        /// - 网络共享：SQLite 的 WAL 需要共享内存映射，在 SMB 上不可用，改用回滚日志（TRUNCATE）
        ///   并把同步级别提到 FULL；同时设置忙等待，多台电脑同时写时先排队重试而不是直接报 database is locked。
        /// </summary>
        private void ConfigureJournal(IFreeSql fsql = null)
        {
            try
            {
                fsql ??= FreeSql;
                if (IsNetworkFolder)
                {
                    // 网络共享上用 DELETE：每次提交后删掉回滚日志，避免 TRUNCATE 在 SMB 上
                    // 留下未释放的日志句柄；万一写入被中断，新连接也能正常回滚热日志
                    fsql.Ado.ExecuteNonQuery("PRAGMA journal_mode=DELETE;");
                    fsql.Ado.ExecuteNonQuery("PRAGMA synchronous=FULL;");
                }
                else
                {
                    fsql.Ado.ExecuteNonQuery("PRAGMA journal_mode=WAL;");
                }
                fsql.Ado.ExecuteNonQuery("PRAGMA busy_timeout=" + SqliteBusyTimeoutMs + ";");
            }
            catch (Exception ex)
            {
                _logger.Warn($"设置数据库日志模式/忙等待失败（继续运行）: {ex.Message}");
            }
        }

        /// <summary>
        /// <summary>
        /// 旧数据补齐「单体去向」：有回线RT工令→入库，没有→报废（仅填充空值，幂等；
        /// 该必填字段上线前的历史记录由此一次性归位）。
        /// </summary>
        private void BackfillRequisitionDisposition()
        {
            try
            {
                int toStockIn = FreeSql.Ado.ExecuteNonQuery(
                    $"UPDATE requisitions SET Disposition = '{RequisitionDispositionKind.StockIn}' WHERE (Disposition IS NULL OR Disposition = '') AND ReturnRtOrder IS NOT NULL AND ReturnRtOrder != ''");
                int toScrap = FreeSql.Ado.ExecuteNonQuery(
                    $"UPDATE requisitions SET Disposition = '{RequisitionDispositionKind.Scrap}' WHERE Disposition IS NULL OR Disposition = ''");
                if (toStockIn + toScrap > 0)
                {
                    _logger.Info($"单体去向回填完成：入库 {toStockIn} 条、报废 {toScrap} 条（按有无回线RT工令判定）");
                }
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "单体去向回填失败（不影响启动）");
            }
        }

        /// <summary>
        /// 报告状态改名迁移：这个状态以前叫「已完成」，现在叫「已上传」（判定口径也换成了两层校验）。
        /// 把历史数据里的旧值一次性改成新值，避免下拉框匹配不上显示成空白。幂等。
        /// </summary>
        private void MigrateReportStatusText()
        {
            try
            {
                int changed = FreeSql.Ado.ExecuteNonQuery(
                    $"UPDATE plans SET ReportStatus = '{ReportStatusKind.Complete}' WHERE ReportStatus = '{ReportStatusKind.LegacyComplete}'");
                if (changed > 0)
                {
                    _logger.Info($"报告状态改名迁移完成：已完成 → 已上传，共 {changed} 条");
                }
            }
            catch (Exception ex)
            {
                _logger.Warn(ex, "报告状态改名迁移失败（不影响启动）");
            }
        }

        /// <summary>
        /// 旧版数据迁移：单表（plans）拆分为 plans/requisitions 后，将 plans 表中遗留的领退字段一次性迁移到 requisitions 表；
        /// 同时清洗旧日期文本（无法解析的置空，避免 FreeSql 读取 DateTime 崩溃）
        /// </summary>
        private void MigrateLegacyPlansToRequisitions()
        {
            try
            {
                // 清理早期版本创建的已废弃唯一索引（回线RT工令/WorkOrder 可对应多条记录）
                FreeSql.Ado.ExecuteNonQuery("DROP INDEX IF EXISTS uk_req_return_rt");
                FreeSql.Ado.ExecuteNonQuery("DROP INDEX IF EXISTS uk_req_workorder");

                // 仅当 plans 表仍存在旧领退列时执行清洗
                bool hasLegacyColumn = FreeSql.Ado.ExecuteScalar(
                    "SELECT COUNT(*) FROM pragma_table_info('plans') WHERE name = 'RequisitionNo'") is long l && l > 0;
                if (hasLegacyColumn)
                {
                    // 清洗旧日期文本：无法被 SQLite DateTime 转换解析的（非 ISO 格式）置空
                    foreach (string col in new[] { "StartDate", "EndDate", "RequisitionDate", "ReturnDate", "StockInDate", "CreatedAt", "UpdatedAt" })
                    {
                        FreeSql.Ado.ExecuteNonQuery(
                            $"UPDATE plans SET {col} = NULL WHERE {col} IS NOT NULL AND {col} != '' AND {col} NOT LIKE '____-__-__%'");
                    }
                }

                // 仅当 requisitions 表为空（或含旧日期文本需重迁）且 plans 表仍存在旧领退列时执行迁移
                long badDates = (long)FreeSql.Ado.ExecuteScalar(
                    "SELECT COUNT(*) FROM requisitions WHERE (RequisitionDate IS NOT NULL AND RequisitionDate != '' AND RequisitionDate NOT LIKE '____-__-__%') OR (ReturnDate IS NOT NULL AND ReturnDate != '' AND ReturnDate NOT LIKE '____-__-__%') OR (StockInDate IS NOT NULL AND StockInDate != '' AND StockInDate NOT LIKE '____-__-__%')");
                if (badDates > 0)
                {
                    // 旧迁移写入的日期文本无法解析，清空后重新按行解析迁移
                    FreeSql.Ado.ExecuteNonQuery("DELETE FROM requisitions");
                    _logger.Info("检测到领退表旧日期文本，已清空准备重新迁移");
                }
                bool requisitionsEmpty = FreeSql.Select<Requisition>().Count() == 0;
                if (!hasLegacyColumn || !requisitionsEmpty)
                {
                    return;
                }
                int migrated = 0;
                System.Data.DataTable rows = FreeSql.Ado.ExecuteDataTable(
                    "SELECT RequisitionDate, RequisitionNo, ModelName, OutQty, SN, SnFilePath, DC, Rev, WorkOrder, ReturnRtOrder, ReturnQty, LineNo, ReturnDate, StockInNo, StockInQty, StockInDate, Remark, CreatedBy, CreatedAt, UpdatedBy, UpdatedAt FROM plans WHERE RequisitionNo IS NOT NULL AND RequisitionNo != ''");
                foreach (System.Data.DataRow row in rows.Rows)
                {
                    Requisition req = new()
                    {
                        RequisitionDate = ParseDate(row["RequisitionDate"] as string),
                        RequisitionNo = NullIfEmpty(row["RequisitionNo"] as string),
                        ModelName = NullIfEmpty(row["ModelName"] as string),
                        OutQty = NullIfEmpty(row["OutQty"] as string),
                        SN = NullIfEmpty(row["SN"] as string),
                        SnFilePath = NullIfEmpty(row["SnFilePath"] as string),
                        DC = NullIfEmpty(row["DC"] as string),
                        Rev = NullIfEmpty(row["Rev"] as string),
                        WorkOrder = NullIfEmpty(row["WorkOrder"] as string),
                        ReturnRtOrder = NullIfEmpty(row["ReturnRtOrder"] as string),
                        ReturnQty = NullIfEmpty(row["ReturnQty"] as string),
                        LineNo = NullIfEmpty(row["LineNo"] as string),
                        ReturnDate = ParseDate(row["ReturnDate"] as string),
                        StockInNo = NullIfEmpty(row["StockInNo"] as string),
                        StockInQty = NullIfEmpty(row["StockInQty"] as string),
                        StockInDate = ParseDate(row["StockInDate"] as string),
                        Remark = NullIfEmpty(row["Remark"] as string),
                        CreatedBy = NullIfEmpty(row["CreatedBy"] as string),
                        CreatedAt = ParseDate(row["CreatedAt"] as string),
                        UpdatedBy = NullIfEmpty(row["UpdatedBy"] as string),
                        UpdatedAt = ParseDate(row["UpdatedAt"] as string)
                    };
                    FreeSql.Insert(req).ExecuteAffrows();
                    migrated++;
                }
                if (migrated > 0)
                {
                    _logger.Info($"旧数据迁移完成: 领退表 {migrated} 条");
                }
            }
            catch (Exception ex)
            {
                _logger.Warn($"旧数据迁移跳过: {ex.Message}");
            }
        }

        /// <summary>
        /// 兼容旧数据的日期解析：ISO 格式、中文月日（年份推断）、数字斜杠格式
        /// </summary>
        private static DateTime? ParseDate(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }
            if (DateTime.TryParseExact(text, ["yyyy-MM-dd HH:mm:ss.fff", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd", "yyyy/M/d", "M/d/yyyy"],
                System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out DateTime dt))
            {
                return dt;
            }
            System.Text.RegularExpressions.Match m = System.Text.RegularExpressions.Regex.Match(text, @"(\d{1,2})\s*月\s*(\d{1,2})\s*日");
            if (m.Success && int.TryParse(m.Groups[1].Value, out int month) && int.TryParse(m.Groups[2].Value, out int day))
            {
                try
                {
                    return new DateTime(DateTime.Now.Year, month, day);
                }
                catch
                {
                    return null;
                }
            }
            return DateTime.TryParse(text, out DateTime dt2) ? dt2 : null;
        }

        private static string NullIfEmpty(string s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

        /// <summary>
        /// 将相对 OleDir 的附件路径转为绝对路径；绝对路径原样返回
        /// </summary>
        public string ResolveAttachmentPath(string relativeOrAbsolute)
        {
            if (string.IsNullOrWhiteSpace(relativeOrAbsolute))
            {
                return null;
            }
            return Path.IsPathRooted(relativeOrAbsolute)
                ? relativeOrAbsolute
                : Path.Combine(OleDir, relativeOrAbsolute);
        }

        /// <summary>还原替换库文件时等待本机短暂占用的重试次数</summary>
        private const int ReplaceRetryCount = 10;

        /// <summary>每次等待文件释放的间隔（毫秒）</summary>
        private const int ReplaceRetryDelayMs = 500;

        /// <summary>
        /// 还原用：释放数据库连接，把数据库文件替换成给定的文件（并清掉 -wal/-shm/-journal 旁挂文件）。
        /// 原库先改名再复制新库，复制失败会把原库改回来，不会出现「新库没写上、旧库也没了」。
        /// 替换期间暂停其它线程获取数据库连接；文件被占用时会等待重试（本机其它线程刚用完连接、
        /// 定时任务刚好在查库等短暂占用可以自行等过去），仍被其它电脑占用则中止还原并重新连回原库。
        /// 替换成功后本实例不再对外提供连接，调用方必须重启程序。
        /// </summary>
        public void ReplaceDatabaseFile(string newDbFile, IProgress<string> progress = null)
        {
            if (string.IsNullOrWhiteSpace(newDbFile) || !File.Exists(newDbFile))
            {
                throw new FileNotFoundException("要还原的数据库文件不存在", newDbFile);
            }

            lock (_freeSqlGate)
            {
                if (_disposed)
                {
                    throw new ObjectDisposedException(nameof(DatabaseService), "数据库连接已释放");
                }
                if (_maintenance)
                {
                    throw new InvalidOperationException("另一个数据库维护操作正在执行，请稍后再试");
                }
                _maintenance = true;
                _restoredPendingRestart = false;
                try
                {
                    DisposeFreeSqlQuietly();
                    _freeSql = null;
                }
                catch (Exception ex)
                {
                    _logger.Warn($"释放数据库连接时出错（继续替换）：{ex.Message}");
                }
            }

            string oldName = DbPath + ".before-restore";
            bool replaced = false;
            bool oldMoved = false;
            bool originalSafe = true;
            try
            {
                TryDeleteFile(oldName);
                try
                {
                    MoveWithRetry(DbPath, oldName, progress);
                    oldMoved = true;
                }
                catch (Exception ex)
                {
                    throw new IOException(
                        $"数据库文件无法替换（{DbPath}）：{ex.Message}{Environment.NewLine}" +
                        "最常见的原因是还有别的电脑开着本程序占用着数据库文件（本机刚有查询时也可能短暂占用）；" +
                        "请先让其它客户端退出程序后重试，原数据库没有被改动。", ex);
                }
                try
                {
                    DeleteSidecarFiles();
                    try
                    {
                        File.Copy(newDbFile, DbPath, true);
                    }
                    catch (Exception ex)
                    {
                        // 复制失败：把原库改回原名，保证不会两头空
                        originalSafe = RollbackOriginal(oldName, ref oldMoved);
                        throw new IOException($"写入还原后的数据库文件失败：{ex.Message}", ex);
                    }
                    DatabaseBackupService.ClearSqlitePools();
                    DeleteSidecarFiles();
                    TryDeleteFile(oldName);
                    oldMoved = false;
                    replaced = true;
                    _logger.Warn($"数据库文件已替换为还原文件：{newDbFile} → {DbPath}（需要重启程序）");
                }
                catch (IOException)
                {
                    throw;
                }
                catch
                {
                    if (oldMoved)
                    {
                        originalSafe = RollbackOriginal(oldName, ref oldMoved);
                    }
                    throw;
                }
            }
            finally
            {
                if (!replaced && oldMoved)
                {
                    originalSafe = RollbackOriginal(oldName, ref oldMoved);
                }
                lock (_freeSqlGate)
                {
                    try
                    {
                        if (replaced)
                        {
                            _restoredPendingRestart = true;
                        }
                        else if (originalSafe && File.Exists(DbPath))
                        {
                            // 还原失败：重新连回原数据库，后续刷新列表/界面操作不会因为连接为空而报空引用
                            ReopenLocked("还原失败后恢复数据库连接");
                        }
                    }
                    finally
                    {
                        _maintenance = false;
                        Monitor.PulseAll(_freeSqlGate);
                    }
                }
            }
        }

        /// <summary>
        /// 把原库改回正式文件名（复制新库失败后的回滚）。
        /// 成功返回 true；返回 false 说明原库仍在 .before-restore，需要人工处理。
        /// </summary>
        private bool RollbackOriginal(string oldName, ref bool oldMoved)
        {
            try
            {
                if (File.Exists(DbPath))
                {
                    File.Delete(DbPath);
                }
                File.Move(oldName, DbPath);
                oldMoved = false;
                DeleteSidecarFiles();
                return true;
            }
            catch (Exception ex)
            {
                _logger.Error(ex, $"还原失败后回滚数据库文件失败：{oldName} → {DbPath}");
                try
                {
                    if (File.Exists(oldName))
                    {
                        File.Copy(oldName, DbPath, true);
                        TryDeleteFile(oldName);
                        oldMoved = false;
                        DeleteSidecarFiles();
                        return true;
                    }
                }
                catch (Exception copyEx)
                {
                    _logger.Error(copyEx, $"还原失败后复制原库回正式位置也失败：{oldName} → {DbPath}");
                }
                return false;
            }
        }

        /// <summary>改名替换带重试：本机定时任务/后台查询可能短暂占着库文件，等它释放再改名</summary>
        private static void MoveWithRetry(string source, string destination, IProgress<string> progress)
        {
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    File.Move(source, destination);
                    return;
                }
                catch (Exception ex) when (attempt < ReplaceRetryCount && IsSharingViolation(ex))
                {
                    progress?.Report($"数据库文件暂时被占用，正在等待释放（{attempt}/{ReplaceRetryCount - 1}）…");
                    Thread.Sleep(ReplaceRetryDelayMs);
                }
            }
        }

        /// <summary>是否是 Windows 文件共享冲突（另一个进程/线程正打开着该文件）</summary>
        internal static bool IsSharingViolation(Exception ex)
        {
            if (!(ex is IOException))
            {
                return false;
            }
            int code = ex.HResult & 0xFFFF;
            return code == 32 || code == 33; // ERROR_SHARING_VIOLATION / ERROR_LOCK_VIOLATION
        }

        /// <summary>删除数据库旁挂的日志文件（WAL/SHM/回滚日志）</summary>
        private void DeleteSidecarFiles()
        {
            TryDeleteFile(DbPath + "-wal");
            TryDeleteFile(DbPath + "-shm");
            TryDeleteFile(DbPath + "-journal");
        }

        private static void TryDeleteFile(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (Exception ex)
            {
                LogManager.GetCurrentClassLogger().Warn($"删除文件失败（{path}）: {ex.Message}");
            }
        }

        public void Dispose()
        {
            lock (_freeSqlGate)
            {
                if (_disposed)
                {
                    return;
                }
                _disposed = true;
                _recoveryNeeded = false;
                try
                {
                    _freeSql?.Dispose();
                }
                catch (Exception ex)
                {
                    _logger.Warn($"释放数据库连接时出错：{ex.Message}");
                }
                _freeSql = null;
                try
                {
                    SQLiteConnection.ClearAllPools();
                }
                catch
                {
                }
                Monitor.PulseAll(_freeSqlGate);
            }
            _logger.Info("数据库连接已释放");
        }
    }
}
