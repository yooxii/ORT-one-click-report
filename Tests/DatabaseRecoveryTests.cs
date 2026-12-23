using NUnit.Framework;
using ORT一键报告.Services;
using System;
using System.IO;

namespace ORT一键报告.Tests
{
    /// <summary>
    /// 回归：网络共享上的 SQLite 偶发 I/O 中断后，会留下「disk I/O error」这类只有重开连接才能恢复的错误；
    /// 自动上传遇到它时会清理连接池并重试。这里验证哪些错误该恢复、哪些不该乱试。
    /// </summary>
    [TestFixture]
    public class DatabaseRecoveryTests
    {
        [Test]
        public void DiskIOError_应该尝试恢复连接()
        {
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("disk I/O error disk I/O error")), Is.True);
            Assert.That(DatabaseService.IsRecoverableSqliteError(new InvalidOperationException("SQLite Error 10: 'disk I/O error'.")), Is.True);
        }

        [Test]
        public void UnableToOpenDatabaseFile_应该尝试恢复连接()
        {
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("unable to open database file")), Is.True);
        }

        [Test]
        public void 内层异常是IO错误_也应该恢复()
        {
            Exception inner = new Exception("disk I/O error");
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("数据库操作失败", inner)), Is.True);
        }

        [Test]
        public void 锁等待或数据库损坏_不当作连接失效处理()
        {
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("database is locked")), Is.False);
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("database disk image is malformed")), Is.False);
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("no such table: plans")), Is.False);
            Assert.That(DatabaseService.IsRecoverableSqliteError(null), Is.False);
        }

        [Test]
        public void 连接字符串_每条连接都带30秒忙等待()
        {
            string cs = DatabaseService.BuildConnectionString(@"Z:\ORT\Data\ort_plans.db", true);
            Assert.That(cs, Does.Contain(@"Data Source=Z:\ORT\Data\ort_plans.db"));
            Assert.That(cs, Does.Contain("BusyTimeout=30000"));
            Assert.That(cs, Does.Contain("Default Timeout=60"));
            // 日志模式不能在连接字符串里强制：池里还有连接时切模式反而会立刻报 database is locked
            Assert.That(cs, Does.Not.Contain("Journal Mode"));
        }

        [Test]
        public void 锁等待类错误_与连接失效分开识别()
        {
            Assert.That(DatabaseService.IsLockedSqliteError(new Exception("database is locked database is locked")), Is.True);
            Assert.That(DatabaseService.IsLockedSqliteError(new Exception("database table is locked")), Is.True);
            Assert.That(DatabaseService.IsLockedSqliteError(new Exception("SQLite Error 5: 'database is locked'.")), Is.True);
            Assert.That(DatabaseService.IsLockedSqliteError(new Exception("disk I/O error")), Is.False);
            Assert.That(DatabaseService.IsRecoverableSqliteError(new Exception("database is locked")), Is.False);
        }

        [Test]
        public void 文件被占用错误_按共享冲突识别并等待重试()
        {
            // ERROR_SHARING_VIOLATION = 32、ERROR_LOCK_VIOLATION = 33
            Assert.That(DatabaseService.IsSharingViolation(new IOException("另一个进程正在使用此文件", unchecked((int)0x80070020))), Is.True);
            Assert.That(DatabaseService.IsSharingViolation(new IOException("锁冲突", unchecked((int)0x80070021))), Is.True);
            Assert.That(DatabaseService.IsSharingViolation(new IOException("文件已存在", unchecked((int)0x80070050))), Is.False);
            Assert.That(DatabaseService.IsSharingViolation(new UnauthorizedAccessException("拒绝访问")), Is.False);
            Assert.That(DatabaseService.IsSharingViolation(null), Is.False);
        }
    }
}
