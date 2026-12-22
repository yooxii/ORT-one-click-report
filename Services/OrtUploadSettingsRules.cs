using ORT一键报告.Models;

namespace ORT一键报告.Services
{
    /// <summary>
    /// 自动上传预设有无填齐的判断（界面提示与自动打开设置窗口共用）。
    /// 计划表右键自动上传需要测试人员 + 上传人员都齐全；批量窗口的「新增计划」只需要测试人员、「上传报告」只需要上传人员。
    /// </summary>
    public static class OrtUploadSettingsRules
    {
        public static bool IsComplete(SapSettings settings)
        {
            return IsComplete(settings, requireTestUser: true, requireUploadUser: true);
        }

        public static bool IsComplete(SapSettings settings, bool requireTestUser, bool requireUploadUser)
        {
            if (requireTestUser && string.IsNullOrWhiteSpace(settings?.OrtTestUser))
            {
                return false;
            }
            if (requireUploadUser && string.IsNullOrWhiteSpace(settings?.OrtUploadUser))
            {
                return false;
            }
            return true;
        }

        /// <summary>返回缺少的项目（例如「预设测试人员」「预设测试人员与上传人员」）；齐全返回空串。</summary>
        public static string MissingUsers(SapSettings settings, bool requireTestUser = true, bool requireUploadUser = true)
        {
            bool missingTest = requireTestUser && string.IsNullOrWhiteSpace(settings?.OrtTestUser);
            bool missingUpload = requireUploadUser && string.IsNullOrWhiteSpace(settings?.OrtUploadUser);
            if (missingTest && missingUpload)
            {
                return "预设测试人员与上传人员";
            }
            if (missingTest)
            {
                return "预设测试人员";
            }
            if (missingUpload)
            {
                return "预设上传人员";
            }
            return "";
        }
    }
}
