using NUnit.Framework;
using ORT一键报告.Services;
using System;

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
    }
}
