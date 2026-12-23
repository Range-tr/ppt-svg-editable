// 界面语言：默认跟随 Office（中文界面显示中文，否则显示英文），也可以在“设置”里指定。
using System;
using Microsoft.Win32;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PptSvgEditable
{
    static class Lang
    {
        const string Name = "Language";
        static bool zh;

        /// <summary>用户的选择："zh"、"en"，或者空字符串表示跟随 PowerPoint。</summary>
        public static string Choice { get; private set; }

        public static string Title { get { return T("SVG 可编辑", "SVG Editable"); } }

        public static void Init(PPT.Application app)
        {
            using (RegistryKey r = Registry.CurrentUser.OpenSubKey(Shortcuts.Store)) Choice = r == null ? "" : r.GetValue(Name) as string ?? "";
            Use(app);
        }

        public static void Set(PPT.Application app, string choice)
        {
            using (RegistryKey r = Registry.CurrentUser.CreateSubKey(Shortcuts.Store))
                if (choice == "") r.DeleteValue(Name, false); else r.SetValue(Name, choice);
            Choice = choice;
            Use(app);
        }

        static void Use(PPT.Application app)
        {
            // 环境变量 PPT_SVG_LANG=en 或 zh 代替“跟随 PowerPoint”，便于测试和截图
            string s = Choice != "" ? Choice : Environment.GetEnvironmentVariable("PPT_SVG_LANG") ?? "";
            zh = s != "" ? s.StartsWith("zh", StringComparison.OrdinalIgnoreCase)
                : ((int)app.LanguageSettings.get_LanguageID(Office.MsoAppLanguageID.msoLanguageIDUI) & 0x3FF) == 4; // 主语言编号 4 = 中文
        }

        public static string T(string chinese, string english) { return zh ? chinese : english; }
    }
}
