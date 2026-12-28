using System;
using System.Drawing;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyProduct("WeChat Article Archive")]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]

// Selected once per process. Never save the user's title in the repository.
internal static class Series
{
    public static string Title { get; private set; }
    public static string Pattern { get { return Regex.Escape(Title); } }

    public static void Select(string name, string ending = "")
    {
        if (Title != null) throw new InvalidOperationException("如需换刊，请重新打开程序。");
        name = name.Trim();
        if (name.StartsWith("《") && name.EndsWith("》"))
            name = name.Substring(1, name.Length - 2).Trim();
        if (name.Length == 0 || name.Length > 60 || Regex.IsMatch(name, @"[《》\p{Cc}]"))
            throw new ArgumentException("请输入 1 至 60 个字符的刊名，不含书名号。");
        Title = "《" + name + "》";
        Ending = ending.Trim();
        Heading = new Regex("^" + Pattern +
            @"[\p{Zs}\t\u200b\u200e]*(?:(?:(?<kind>[\p{L}]{1,12})[ \t:：\p{Zs}]*)?" +
            @"(?<first>[0-9]{6,8})(?![0-9])(?:[ \t]*[-—–~～至][ \t]*(?<last>[0-9]{4,8})(?![0-9]))?" +
            @"(?:[ \t]*(?<edition>[\p{Lo}]{1,3})(?=$|[\s\p{Ps}]))?|(?=\r?$))",
            RegexOptions.Compiled | RegexOptions.Multiline);
    }

    public static string Ending { get; private set; }
    public static Regex Heading { get; private set; }

    // Discover labels from the document rather than embedding a vocabulary.
    const string Label = @"\p{Ps}[ \t]*(?<name>[\p{L}\p{Nd}_·-]{1,16})[ \t]*\p{Pe}";
    public static readonly Regex Section = new Regex(Label, RegexOptions.Compiled);
    public static readonly Regex Item = new Regex(@"(?m)^[ \t]*(?<number>\d{1,3})[.．、][ \t]+", RegexOptions.Compiled);

    public static bool EndsHere(string line)
    {
        return Ending.Length > 0 && line.TrimEnd().EndsWith(Ending, StringComparison.Ordinal);
    }

    public static bool HasStructure(string body, bool dated)
    {
        var text = body.Trim();
        if (text.Length < 8) return false;
        if (!dated) return text.Length >= 80 && Section.Matches(text).Count >= 2;
        return EndsHere(text) || Section.IsMatch(text) || Item.IsMatch(text) || text.Length >= 60;
    }

    public static string DateKey(string value)
    {
        DateTime date;
        string raw = value.Length == 6 ? "20" + value : value;
        return DateTime.TryParseExact(raw, "yyyyMMdd", CultureInfo.InvariantCulture,
            DateTimeStyles.None, out date) ? date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "";
    }

    public static bool Choose()
    {
        using (var dialog = new Form {
            Text = "设置刊名", ClientSize = new Size(460, 244),
            Font = SystemFonts.MessageBoxFont, StartPosition = FormStartPosition.CenterScreen,
            FormBorderStyle = FormBorderStyle.FixedDialog, MinimizeBox = false, MaximizeBox = false
        }) {
            var box = new TextBox { Left = 20, Top = 54, Width = 420, MaxLength = 62 };
            var ending = new TextBox { Left = 20, Top = 120, Width = 420, MaxLength = 60 };
            var ok = new Button { Left = 336, Top = 190, Width = 104, Height = 32, Text = "继续" };
            var info = new Label { Left = 20, Top = 156, Width = 420, Height = 26,
                                   Text = "采集和汇总请使用相同的刊名。关闭后不保留设置。" };
            ok.Click += delegate {
                try { Select(box.Text, ending.Text); dialog.DialogResult = DialogResult.OK; }
                catch (ArgumentException e) { info.Text = e.Message; }
            };
            dialog.Controls.AddRange(new Control[] { box, ending, ok, info,
                new Label { Left = 20, Top = 91, Width = 420, Height = 25,
                            Text = "可选的结尾文本（填写后仅采集以此结尾的文章）" },
                new Label { Left = 20, Top = 19, Width = 420, Height = 27,
                            Text = "输入消息标题中《》内的刊名，例如“社区周报”。" } });
            dialog.AcceptButton = ok;
            return dialog.ShowDialog() == DialogResult.OK;
        }
    }
}
