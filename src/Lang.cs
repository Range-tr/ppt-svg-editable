// 界面语言：Office 界面是中文时显示中文，否则显示英文。
using System;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    static class Lang
    {
        static bool zh;

        public static string Title { get { return T("SVG 可编辑", "SVG Editable"); } }

        public static void Init(PPT.Application app)
        {
            // 环境变量 PPT_SVG_LANG=en 或 zh 可以强制指定，便于测试和截图
            string force = Environment.GetEnvironmentVariable("PPT_SVG_LANG");
            if (!string.IsNullOrEmpty(force)) { zh = force.StartsWith("zh", StringComparison.OrdinalIgnoreCase); return; }
            zh = ((int)app.LanguageSettings.get_LanguageID(Office.MsoAppLanguageID.msoLanguageIDUI) & 0x3FF) == 4; // 主语言编号 4 = 中文
        }

        public static string T(string chinese, string english) { return zh ? chinese : english; }
    }
}
