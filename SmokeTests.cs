using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;

class SmokeTests
{
    static void Check(bool ok, string name)
    {
        if (!ok) throw new Exception("FAIL " + name);
        Console.WriteLine("PASS " + name);
    }

    // No desktop calls. Change the simulated page twice, then stop at the end.
    class Pages : IChatPages
    {
        public string[] pages;
        public int position, waits;
        public bool cancelled;
        public void CheckArea() { if (cancelled) throw new OperationCanceledException(); }
        public void WaitChecked(int ms) { waits++; }
        public bool? TopHint() { return null; }
        public void Scroll(bool down)
        {
            if (!down) throw new InvalidOperationException();
            position = Math.Min(pages.Length - 1, position + 1);
        }
        public Target.Page Read(bool single)
        {
            var result = new Target.Page { count = 1, edge = position.ToString() };
            result.items.Add(pages[position]);
            return result;
        }
    }

    static int Main(string[] args)
    {
        try { Run(args.Length==1); return 0; }
        catch (Exception error)
        {
            for (Exception e=error; e!=null; e=e.InnerException)
                Console.WriteLine(e.GetType().Name+" "+e.Message);
            return 1;
        }
    }

    static string[] WorkbookText(string folder)
    {
        using (var zip = ZipFile.OpenRead(Directory.GetFiles(folder,"*.xlsx").Single()))
        {
            var docs = zip.Entries.Where(e=>e.FullName.StartsWith("xl/worksheets/")).Select(e=>{
                using(var stream=e.Open()) return XDocument.Load(stream);
            }).ToList();
            Check(docs.Count==6 && !docs.Any(d=>d.ToString().Contains("private-source")), "six sheets without private paths");
            return docs.SelectMany(d=>d.Descendants().Where(x=>x.Name.LocalName=="t")).Select(x=>x.Value).ToArray();
        }
    }

    static void Run(bool strict)
    {
        const string tail = "End of notice";
        Series.Select("Workshop (A)+", strict ? tail : "");
        string title = Series.Title;
        string normal = title + "20310210\nCommunity garden\n[Venue] West lawn\n[Time] Noon\n" + tail;
        string variant = normal.Replace("West", "East");
        string secondPost = title + "20310211\n[Location] North gate\n[Event] Plant swap\n" + tail;
        string schedule = title + "Plan 310215-0218\n1. Collect tools\n2. Return tools\n" + tail;
        string bare = normal.Replace("20310210", "").Replace("West lawn", new string('A', 110));
        string bulletin = title + "20310220\n[News] New benches\n[News] Trees planted\n" + tail;
        Check(new[]{normal,secondPost,schedule,bare,bulletin}.All(s=>Target.ParseItem(s)==s), "literal title and variable sections");
        Check(Target.ParseItem(normal.Replace(title,"《Other》"))==null && Target.ParseItem("unrelated")==null, "ignore unrelated text");
        Check((Target.ParseItem(normal.Replace(tail,""))==null)==strict, "optional end filter");
        Check(Target.SplitArticles(normal + "\n\n" + secondPost).Count==2, "multi-article message");
        Check(!Issue.Similar("开放日", "天气预告"), "different non-Latin leads");
        string dir = Path.Combine(Path.GetTempPath(), "archive-test-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            Check(ArticleText.FileName(null)=="原文.txt" &&
                Enumerable.Range(0,3).Select(i=>ArticleText.FileName(i)).SequenceEqual(
                    new[]{"原文_群A.txt","原文_群B.txt","原文_群C.txt"}), "single file and legacy group names");
            string first = Path.Combine(dir,ArticleText.FileName(null));
            string legacy = Path.Combine(dir,ArticleText.FileName(1));
            File.WriteAllText(legacy,bulletin,new UTF8Encoding(true));
            File.WriteAllText(first,normal,new UTF8Encoding(true));
            var pages = new Pages {pages = new[] {normal, secondPost, variant}};
            var run = new Collector(pages,first,true,null,normal);
            run.Run();
            Check(run.total == 3 && run.added == 2 && pages.waits == 6, "supplement, deduplicate and stop");
            Check(File.ReadAllText(Directory.GetFiles(Path.Combine(dir,"补采备份")).Single()) == normal, "backup before supplement");
            var set = ArticleText.Existing(first);
            Check(!ArticleText.Append(first,set,secondPost.Replace("North gate","North  gate")), "ignore spacing only");
            byte[] bytes = File.ReadAllBytes(first);
            pages.cancelled = true;
            try { new Collector(pages,first,true,2,null).Run(); throw new Exception("did not stop"); }
            catch (OperationCanceledException) { }
            Check(bytes.SequenceEqual(File.ReadAllBytes(first)), "cancel preserves file");
            Check(File.ReadAllText(legacy)==bulletin, "single supplement leaves group files unchanged");
            string single = Path.Combine(dir,"single");
            Merge.Run(new[]{first},single,s=>{},false);
            var one=WorkbookText(single);
            Check(one.Contains(normal) && one.Contains(variant) && one.Contains(secondPost) && !one.Contains(bulletin),
                "single input keeps variants and excludes other sources");
            Check(!one.Any(x=>System.Text.RegularExpressions.Regex.IsMatch(x,@"群\s*[ABC]|本期未见于|从部分群补入|该段未见于")),
                "no group labels or comparison columns in single mode");
            Check(File.ReadAllText(Path.Combine(single,"文章汇编.txt")).Contains("Plant swap"), "single text export");
            string second = Path.Combine(dir,"private-source-two.txt");
            if (strict) {
                File.WriteAllText(second,normal + "\nprivate chatter");
                Check(Parser.Read(new Input {path=second}).Single().Original()==normal, "end before unrelated text");
            }
            File.WriteAllText(second,string.Join("\n\n",new[]{normal,schedule,bulletin,bare}),new UTF8Encoding(true));
            var all=Parser.Read(new Input {id=1,path=second});
            Check(all.Count==4 && all.Count(x=>x.Undated)==1 && all.Any(x=>x.period.Contains("2031-02-18")), "date range and undated input");
            Check(all.Single(x=>x.Original()==bulletin).parts.Count(p=>p.key=="News")==2,"labels derived from source");
            string output=Path.Combine(dir,"out");
            Merge.Run(new[]{first,"",second},output,s=>{},false);
            var text=WorkbookText(output);
            Check(text.Contains(normal) && text.Contains(variant) && text.Contains(schedule) && text.Contains(bare), "all versions preserved");
            Check(text.Contains("群A") && text.Contains("群C") && !text.Contains("群B"), "empty middle group retains slot C");
            string onlyB=Path.Combine(dir,"onlyB");
            Merge.Run(new[]{"",legacy,""},onlyB,s=>{},false);
            var labeled=WorkbookText(onlyB);
            Check(labeled.Contains("群B") && labeled.Contains(bulletin) && !labeled.Contains("群A"), "one labeled file stays labeled");
        }
        finally { Directory.Delete(dir, true); }
    }
}
