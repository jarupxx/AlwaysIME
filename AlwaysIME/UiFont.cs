using System.Drawing.Text;

// 画面に使うUIフォントを選ぶ。
//  日本語フォント（Meiryo など）が入っていない Windows でも、起動時に例外にならないようにする。
//  優先順: Meiryo → Meiryo UI → Yu Gothic UI → Segoe UI → システムのメッセージフォント
static class UiFont
{
    private static readonly string[] Candidates = { "Meiryo", "Meiryo UI", "Yu Gothic UI", "Segoe UI" };
    private static string familyName;

    public static string FamilyName
    {
        get
        {
            if (familyName == null)
                familyName = Resolve();
            return familyName;
        }
    }

    public static Font Create(float size, FontStyle style = FontStyle.Regular)
    {
        return new Font(FamilyName, size, style);
    }

    private static string Resolve()
    {
        try
        {
            using (InstalledFontCollection installed = new InstalledFontCollection())
            {
                foreach (string candidate in Candidates)
                {
                    foreach (FontFamily family in installed.Families)
                    {
                        if (string.Equals(family.Name, candidate, StringComparison.OrdinalIgnoreCase))
                            return family.Name;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            AppLog.Warn("フォント一覧を取得できませんでした: " + ex.Message);
        }
        // 見つからない場合は、システムが使っているフォントに任せる
        return SystemFonts.MessageBoxFont?.FontFamily.Name ?? "Microsoft Sans Serif";
    }
}
