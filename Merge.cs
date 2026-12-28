using System;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
class Book:IDisposable {
 const string ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main",rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships",pkg="http://schemas.openxmlformats.org/package/2006/relationships";
 ZipArchive zip;StreamWriter writer;int sheet,row;public long count;
 public int limit=500000;
 public Book(string path){
  zip=ZipFile.Open(path,ZipArchiveMode.Create);
  Item("_rels/.rels","<Relationships xmlns='"+pkg+"'><Relationship Id='rId1' Type='"+rel+"/officeDocument' Target='xl/workbook.xml'/></Relationships>");
  Item("xl/styles.xml","<styleSheet xmlns='"+ns+"'><fonts count='2'><font><sz val='11'/><name val='Microsoft YaHei'/></font><font><b/><sz val='11'/><color rgb='FFFFFFFF'/><name val='Microsoft YaHei'/></font></fonts><fills count='5'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill>"+String.Concat(new[]{"FF125752","FFEDF6F5","FFFFF3DA"}.Select(c=>"<fill><patternFill patternType='solid'><fgColor rgb='"+c+"'/><bgColor indexed='64'/></patternFill></fill>"))+"</fills><borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs><cellXfs count='5'>"+String.Concat(new int[]{0,2,3,4,0}.Select((n,j)=>"<xf xfId='0' numFmtId='0' fontId='"+(j==1?1:0)+"' fillId='"+n+"' borderId='0' applyFill='1' applyFont='1' applyAlignment='1'><alignment vertical='center' wrapText='1'/></xf>"))+"</cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles></styleSheet>");

 }
 StreamWriter Open(string name){return new StreamWriter(zip.CreateEntry(name,CompressionLevel.Fastest).Open(),new UTF8Encoding(false),65536);}
 void Item(string name,string value){using(var w=Open(name))w.Write(value);}
 List<string> names=new List<string>(); string[] labels;int[] widths;string current;int page;
 public void Tab(string name,string headers,params int[] widths){
  this.widths=widths;labels=headers.Split('|');current=name;page=0;Start();
 }
 void Start(){
  if(writer!=null)End();page++;names.Add(current+(page==1?"":" "+page));
  sheet++;row=1;writer=Open("xl/worksheets/sheet"+sheet+".xml");
  writer.Write("<worksheet xmlns='"+ns+"'><sheetViews><sheetView workbookViewId='0' showGridLines='0'><pane ySplit='1' topLeftCell='A2' activePane='bottomLeft' state='frozen'/></sheetView></sheetViews><cols>");
  int c=1;foreach(int size in widths){writer.Write("<col min='"+c+"' max='"+c+"' width='"+size+"' customWidth='1'/>");c++;}
  writer.Write("</cols><sheetData><row r='1' ht='31' customHeight='1'>");
  c=0;foreach(string s in labels)Cell(c++,s,1);
  writer.Write("</row>");
 }
 static readonly Regex escaped=new Regex(@"_x[0-9a-fA-F]{4}_",RegexOptions.Compiled);
 void Cell(int i,string value,int style){
  if(value.Length==0)return;
  string v=escaped.Replace(value,m=>"_x005F_"+m.Value.Substring(1));
  v=System.Security.SecurityElement.Escape(v);
  writer.Write("<c r='"+(char)('A'+i)+row+"' s='"+style+"' t='inlineStr'><is><t xml:space='preserve'>"+v+"</t></is></c>");
 }
 public void Row(bool flag,params string[] v){
  if(row>limit)Start();row++;count++;int lines=1;
  for(int i=0;i<v.Length;i++){
   if(v[i].Length>32000)throw new Exception("单个文本段超长，请按期拆分输入后重试。");
   lines=Math.Max(lines,v[i].Split('\n').Sum(t=>1+(t.Sum(c=>c>255?2:1)/Math.Max(5,widths[i]-3))));
  }
  writer.Write("<row r='"+row+"' ht='"+Math.Min(404,11+18*lines)+"' customHeight='1'>");
  for(int i=0;i<v.Length;i++)Cell(i,v[i],flag?3:row%2==0?0:2);
  writer.Write("</row>");
 }
 void End(){writer.Write("</sheetData><autoFilter ref='A1:"+(char)('A'+widths.Length-1)+row+"'/></worksheet>");writer.Dispose();}
 public void Dispose(){
  try{
   if(writer!=null)End();
   var types=new StringBuilder("<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/>");
   var relations=new StringBuilder("<Relationships xmlns='"+pkg+"'><Relationship Id='styles' Type='"+rel+"/styles' Target='styles.xml'/>");
   var wb=new StringBuilder("<workbook xmlns='"+ns+"' xmlns:r='"+rel+"'><sheets>");
   for(int j=1;j<=sheet;j++){
    types.Append("<Override PartName='/xl/worksheets/sheet"+j+".xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>");
    relations.Append("<Relationship Id='rId"+j+"' Type='"+rel+"/worksheet' Target='worksheets/sheet"+j+".xml'/>");
    wb.Append("<sheet name='"+names[j-1]+"' sheetId='"+j+"' r:id='rId"+j+"'/>");
   }
   Item("[Content_Types].xml",types+"</Types>");Item("xl/_rels/workbook.xml.rels",relations+"</Relationships>");Item("xl/workbook.xml",wb+"</sheets></workbook>");
  }finally{zip.Dispose();}
 }
}

class Input {
 public int id,n,skip; public string path; public bool unlabeled;
 public string group{get{return unlabeled?"原文":"群"+"ABC"[id];}}
 public List<string> warnings=new List<string>();
 static IEnumerable<XElement> Elements(ZipArchiveEntry entry,string tag){
  using(var f=entry.Open())using(var r=XmlReader.Create(f,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null})){
   while(r.Read())if(r.NodeType==XmlNodeType.Element&&r.LocalName==tag)
     using(var sub=r.ReadSubtree())yield return XElement.Load(sub);
  }
 }
 static string Rich(XElement c){return String.Concat(c.Descendants().Where(x=>x.Name.LocalName=="t").Select(x=>x.Value));}
 public IEnumerable<KeyValuePair<string,string>> Lines(){
  if(path.EndsWith(".txt",StringComparison.OrdinalIgnoreCase)){
   foreach(string t in File.ReadLines(path,new UTF8Encoding(false,true))){
    yield return new KeyValuePair<string,string>("行"+(++n),t);
   }
   yield break;
  }
  using(var z=ZipFile.OpenRead(path)){
   var shared=z.GetEntry("xl/sharedStrings.xml");
   var ss=shared==null?new List<string>():Elements(shared,"si").Select(Rich).ToList();
   int valid=0;
   foreach(var tab in z.Entries.Where(e=>Regex.IsMatch(e.FullName,@"^xl/worksheets/sheet\d+\.xml$")).OrderBy(e=>e.FullName.Length).ThenBy(e=>e.FullName)){
    string col=null,kind=null,scr=null;int row=0;
    string sheet=Regex.Match(tab.Name,@"\d+").Value;
    foreach(var r in Elements(tab,"row")){
     row++;var cells=new Dictionary<string,string>();
     foreach(var c in r.Elements().Where(e=>e.Name.LocalName=="c")){
      string letter=Regex.Match((string)c.Attribute("r")??"","^[A-Z]+").Value;
      if(col!=null&&letter!=col&&letter!=kind&&letter!=scr)continue;
      string type=(string)c.Attribute("t");
      string s=type=="inlineStr"?Rich(c):((string)c.Elements().FirstOrDefault(e=>e.Name.LocalName=="v")??"");
      if(type=="s")s=ss[int.Parse(s)];
      cells[letter]=s;
     }
     if(col==null){
      if(row>12)break;
      col=cells.FirstOrDefault(c=>Regex.IsMatch(c.Value.Trim(),@"^(识别文字|消息内容|聊天内容|正文|文字|内容)$")).Key;
      kind=cells.FirstOrDefault(c=>c.Value=="类别").Key;scr=cells.FirstOrDefault(c=>c.Value=="来源屏号").Key;
      if(col!=null)valid++;continue;
     }
     if(!cells.ContainsKey(col))continue;
     if(kind!=null&&cells.ContainsKey(kind)&&cells[kind]=="时间标记")continue;
     n++;string loc="表"+sheet+"行"+((string)r.Attribute("r")??row.ToString());
     if(scr!=null&&cells.ContainsKey(scr))loc+=" 屏"+cells[scr];
     yield return new KeyValuePair<string,string>(loc,cells[col]);
    }
    if(col==null)warnings.Add("表"+sheet+" 未找到文字列，已跳过");
   }
   if(valid==0)throw new Exception(group+" 缺少“识别文字”或“消息内容”等列，请用原导出表或 UTF-8 文本。");
  }
 }
}
class Part {public string key,text,pos; public int rank;public Article a;}
class Article {
 public Input input;
 public string date, period, title, start, original;
 public bool ended;
 public List<Part> parts=new List<Part>();
 public List<string> warn=new List<string>();
 public bool Undated {get{return string.IsNullOrEmpty(date);}}
 public string code {get{return Undated?"无期号\n"+original:date+" "+period;}}
 public string Original(){return original;}
 public string Lead {get{return parts.Count>0&&parts[0].key=="正文"?parts[0].text:"";}}

 public void Add(string key,string line,string position){
  parts.Add(new Part{a=this,key=key,text=line,pos=position,rank=parts.Count});
 }
 public void Append(string line,string position){
  if(parts.Count==0)Add("正文",line,position);
  else if(parts.Last().text.Length+line.Length>13000)Add("续段 "+parts.Count,line,position);
  else parts.Last().text+="\n"+line;
 }
}

class Parser {
 // Preserve the unmodified input separately from derived labels and comparison keys.
 static readonly Regex signer=new Regex(@"^\s*([\p{L}\p{N}·]{1,12})\s*[:：]",RegexOptions.Compiled);
 static void Parts(Article a,string line,string pos){
  line=line.Trim();
  if(line.Length==0)return;
  var labels=Series.Section.Matches(line);
  if(labels.Count==0){
   var item=Series.Item.Match(line);
   if(item.Success)a.Add("条目 "+item.Groups["number"].Value,line,pos);
   else if(Series.EndsHere(line))a.Add("结尾",line,pos);
   else a.Append(line,pos);
   return;
  }
  if(labels[0].Index>0)a.Append(line.Substring(0,labels[0].Index).Trim(),pos);
  for(int i=0;i<labels.Count;i++){
   var mark=labels[i];
   int end=i+1<labels.Count?labels[i+1].Index:line.Length;
   string section=line.Substring(mark.Index,end-mark.Index).Trim();
   string key=mark.Groups["name"].Value;
   var who=signer.Match(section.Substring(mark.Length));
   if(who.Success)key+=" · "+who.Groups[1].Value;
   if(section.Length==mark.Length)a.warn.Add("请核对独立段标 "+key);
   a.Add(key,section,pos);
  }
 }

 static void Finish(Input f,List<Article> output,Article a,StringBuilder text){
  if(a==null)return;
  a.original=text.ToString().Replace("\r\n","\n").Trim();
  string body=a.original.Substring(a.title.Length);
  if(!Series.HasStructure(body,!a.Undated)){
   f.warnings.Add(a.start+" 文章结构不足，已跳过");return;
  }
  if(a.Undated)a.warn.Add("期号为空或格式有误，按全文区分。");
  if(!a.ended)a.warn.Add("未找到指定结尾，请核对原文范围。");
  output.Add(a);
 }

 public static List<Article> Read(Input f){
  var list=new List<Article>();
  var text=new StringBuilder();
  Article a=null;
  foreach(var kv in f.Lines()){
   foreach(string raw in kv.Value.Replace("\r\n","\n").Replace('\r','\n').Split('\n')){
    string line=raw.Trim();
    var header=Series.Heading.Match(line);
    if(header.Success){
     Finish(f,list,a,text);
     text.Clear();
     string first=header.Groups["first"].Value;
     string end=header.Groups["last"].Value;
     string date=Series.DateKey(first);
     string range="";
     if(end.Length>0){
      if(end.Length==4&&date.Length>0){
       int year=int.Parse(date.Substring(0,4));
       if(String.CompareOrdinal(end,first.Substring(first.Length-4))<0)year++;
       end=year.ToString("0000")+end;
      }
      string until=Series.DateKey(end);
      if(until==""||String.CompareOrdinal(until,date)<0)date="";
      else range=until;
     }
     string key=String.Join(" ",new[]{header.Groups["kind"].Value,range,header.Groups["edition"].Value}.Where(v=>v.Length>0));
     a=new Article{input=f,date=date,period=key,title=header.Value.TrimEnd(),start=kv.Key,ended=Series.Ending.Length==0};
     text.AppendLine(line);
     Parts(a,line.Substring(header.Length),kv.Key);
    }else if(a!=null){
     text.AppendLine(raw);
     Parts(a,line,kv.Key);
    }else if(line.Length>0)f.skip++;
    if(a!=null&&Series.EndsHere(line)){
     a.ended=true;
     Finish(f,list,a,text);
     a=null;
     text.Clear();
    }
   }
  }
  Finish(f,list,a,text);
  return list;
 }
}

class Choice {
 public Part pick;public List<Part> variants;
 public string from,missing,decision; public bool conflict;
 public static string Canon(string v){
  v=v.Normalize(NormalizationForm.FormKC);
  v=Regex.Replace(v,@"(?<=[a-zA-Z0-9])\s+(?=[a-zA-Z0-9])"," ");
  return Regex.Replace(v,@"(?<![a-zA-Z0-9])\s+|\s+(?![a-zA-Z0-9])","");
 }
 public static string Groups(IEnumerable<Part> p){return String.Join("、",p.Select(z=>z.a.input.group).Distinct().OrderBy(s=>s));}
 public Choice(IEnumerable<Part> sets,List<Input> sources){
  variants=sets.ToList();
  var groups=variants.GroupBy(p=>Canon(p.text)).OrderByDescending(g=>g.Select(t=>t.a.input.id).Distinct().Count()).ThenBy(g=>g.Min(t=>t.text.Count(c=>c=='\n'))).ThenByDescending(g=>g.Key.Length).ThenBy(g=>g.First().a.input.id).ToList();
  var top=groups.First();
  if(groups.Count>1&&groups.Select(g=>Regex.Replace(g.Key,@"\s","")).Distinct().Count()==1){
   var best=variants.OrderBy(z=>z.text.Count(c=>c=='\n')).ThenByDescending(z=>z.text.Count(c=>c==' ')).First();
   pick=best;from=Groups(variants.Where(z=>Canon(z.text)==Canon(best.text)));missing=String.Join("、",sources.Where(z=>!variants.Any(p=>p.a.input==z)).Select(z=>z.group));
   conflict=true;decision="仅空白不同，请核对分词";return;
  }
  if(groups.Count>1&&groups.All(g=>groups.Any(t=>t.Key.Contains(g.Key)&&t.Key.Length==groups.Max(z=>z.Key.Length)))){
   top=groups.OrderByDescending(z=>z.Key.Length).First();decision="疑似截断，暂取较全段";
  }else if(variants[0].a.input.unlabeled){
   decision=groups.Count>1?"暂选换行少、较长段":variants.Count>1?"相同段落已合并":"收录";
  }else if(groups.Count>1){
   decision=top.Select(p=>p.a.input.id).Distinct().Count()>groups[1].Select(p=>p.a.input.id).Distinct().Count()?"多群相同，暂选多数":"同票，优先换行少、较长段";
  }else decision=Groups(variants).Contains("、")?"跨群一致":"单群收录";
  conflict=groups.Count>1;
  pick=top.OrderBy(p=>p.text.Count(c=>c=='\n')).ThenBy(p=>p.a.input.id).First();from=Groups(top);
  missing=String.Join("、",sources.Where(z=>!variants.Any(p=>p.a.input==z)).Select(z=>z.group));
  if(!conflict&&missing!=""&&sources.Count>1)decision="已补入";
 }
}
class Issue {
 public List<Article> copies=new List<Article>();public List<Choice> lines=new List<Choice>();
 public List<string> problems=new List<string>();
 public string name,missing,source;public string undatedId="";
 public string Has(int i){int n=copies.Count(a=>a.input.id==i);return n==0?"—":n==1?"有":n+" 份";}
 public static bool Similar(string a,string b){
  a=Regex.Replace(a.ToLowerInvariant(),@"[^\p{L}\p{N}]","");b=Regex.Replace(b.ToLowerInvariant(),@"[^\p{L}\p{N}]","");
  if(a==b)return true;if(Math.Min(a.Length,b.Length)<16)return false;
  if(a.Contains(b)||b.Contains(a))return true;
  Func<string,HashSet<string>> grams=s=>new HashSet<string>(Enumerable.Range(0,s.Length-3).Select(i=>s.Substring(i,4)));
  var x=grams(a);var y=grams(b);
  return 2.0*x.Intersect(y).Count()/(x.Count+y.Count)>.56;
 }
 // Repeated labels are aligned by content and occurrence, not just position.
 void AlignRepeated(){
  var repeated=copies.SelectMany(a=>a.parts.GroupBy(p=>p.key).Where(g=>g.Count()>1).Select(g=>g.Key)).Distinct().ToList();
  foreach(string marker in repeated){
   var sets=copies.Select(a=>a.parts.Where(p=>p.key==marker).ToList()).OrderByDescending(p=>p.Count).ToList();
   var keys=new Dictionary<string,int>(StringComparer.Ordinal);
   foreach(var parts in sets){
    var occur=new Dictionary<string,int>(StringComparer.Ordinal);
    foreach(var p in parts){
     string txt=Choice.Canon(p.text);int n;occur.TryGetValue(txt,out n);occur[txt]=++n;
     string unique=n.ToString()+" "+txt;int index;
     if(!keys.TryGetValue(unique,out index)){index=keys.Count+1;keys.Add(unique,index);}
     p.key=marker+(index==1?"":" #"+index);
    }
   }
   if(keys.Count>sets[0].Count)problems.Add("重复段标存在不同内容，已逐条保留供核对");
  }
 }
 public static List<Issue> Build(List<Article> all,List<Input> sources){
  var result=new List<Issue>();int noDate=0;
  foreach(var set in all.GroupBy(x=>x.code).OrderBy(z=>z.First().Undated).ThenBy(z=>z.First().date).ThenBy(z=>z.First().period,StringComparer.Ordinal)){
   var bins=new List<Issue>();
   foreach(var a in set.OrderByDescending(t=>t.Lead.Length)){
    var bin=a.Lead.Length==0?(bins.Count==1?bins[0]:bins.FirstOrDefault(b=>b.copies.First().Lead.Length==0)):bins.FirstOrDefault(b=>b.copies.All(t=>Similar(a.Lead,t.Lead)));
    if(bin==null){bin=new Issue();bins.Add(bin);}
    bin.copies.Add(a);
   }
   int order=0;
   foreach(var item in bins){
    if(set.First().Undated){item.name="";item.undatedId="待核 "+(++noDate).ToString("000");}
    else item.name=set.Key+(bins.Count>1?" #"+(++order):"");
    if(bins.Count>1)item.problems.Add("同一分组出现多篇或原文差异较大，已分开");
    item.missing=String.Join("、",sources.Where(s=>!item.copies.Any(c=>c.input==s)).Select(s=>s.group));
    item.source=String.Join("、",item.copies.Select(t=>t.input.group).Distinct().OrderBy(s=>s));
    foreach(var a in item.copies)foreach(var w in a.warn)item.problems.Add(a.input.group+" "+w);
    item.AlignRepeated();
    var parts=item.copies.OrderByDescending(c=>c.parts.Count).ThenBy(c=>c.input.id).SelectMany(c=>c.parts).OrderBy(p=>p.rank);
    foreach(var section in parts.GroupBy(p=>p.key)){
     var ch=new Choice(section,sources);item.lines.Add(ch);
     if(ch.conflict)item.problems.Add("异文 "+section.Key);
    }
    result.Add(item);
   }
  }return result;
 }
}
class Merge {
 static string Preview(string s){
  int n=Math.Min(130,s.Length);if(n>0&&Char.IsHighSurrogate(s[n-1]))n--;return s.Substring(0,n);
 }
 public static string Run(string[] paths,string output,Action<string> update,bool demo){
  // A single input has no group label. In comparison mode, empty slots retain their positions.
  bool single=paths.Length==1;
  var sources=new List<Input>();var all=new List<Article>();
  for(int i=0;i<paths.Length;i++){
   if(String.IsNullOrEmpty(paths[i]))continue;
   var f=new Input{id=i,path=paths[i],unlabeled=single};sources.Add(f);update("读取 "+f.group+" …");
   var loaded=Parser.Read(f);all.AddRange(loaded);
   if(loaded.Count==0)f.warnings.Add("未识别到期号，请检查原表标题及换行");
  }
  update("比对日期、分组和各段文字 …");
  var issues=Issue.Build(all,sources);
  string label=demo?"样例_三群模拟":"文章汇编";
  if(!Directory.Exists(output))Directory.CreateDirectory(output);
  string xlsx=Path.Combine(output,label+".xlsx"),txt=Path.Combine(output,label+".txt");
  update("写入汇编、原段和核对清单 …");
  using(var b=new Book(xlsx)){
   if(single)b.Tab("期目","日期与分组|原文份数|段数|异文段数|核对提示|原文开头|无期号索引",24,13,10,13,51,64,15);
   else b.Tab("期目","日期与分组|群 A|群 B|群 C|本期未见于|段数|从部分群补入|异文段数|核对提示|原文开头|无期号索引",24,10,10,10,16,10,16,13,51,64,15);
   foreach(var j in issues){
    var lead=j.lines.FirstOrDefault();
    string conflicts=j.lines.Count(z=>z.conflict).ToString(),notes=String.Join(" / ",j.problems.Distinct()),preview=lead==null?"":Preview(lead.pick.text);
    if(single)b.Row(j.problems.Count>0,j.name,j.copies.Count.ToString(),j.lines.Count.ToString(),conflicts,notes,preview,j.undatedId);
    else b.Row(j.problems.Count>0,j.name,j.Has(0),j.Has(1),j.Has(2),j.missing,j.lines.Count.ToString(),j.lines.Count(z=>z.missing!="").ToString(),conflicts,notes,preview,j.undatedId);
   }
   if(single)b.Tab("逐段汇编","日期与分组|段标或署名|汇编文字（有异文时为暂选）|处理情况|选段位置|无期号索引",24,24,94,27,27,15);
   else b.Tab("逐段汇编","日期与分组|段标或署名|汇编文字（有异文时为暂选）|采用来源|该段未见于|处理情况|选段位置|无期号索引",24,24,94,19,17,27,27,15);
   foreach(var j in issues)foreach(var c in j.lines){
    if(single)b.Row(c.conflict,j.name,c.pick.key,c.pick.text,c.decision,c.pick.pos,j.undatedId);
    else b.Row(c.conflict,j.name,c.pick.key,c.pick.text,c.from,c.missing,c.decision,c.pick.a.input.group+" "+c.pick.pos,j.undatedId);
   }
   b.Tab("核对清单","日期与分组|"+(single?"段标或项目":"段标或群")+"|情况|来源|原文或定位提示|无期号索引",25,25,48,23,100,15);
   foreach(var f in sources)foreach(var w in f.warnings)b.Row(true,"未归期",f.group,"查看原始导出",f.group,w);
   foreach(var j in issues){
    if(j.missing!="")b.Row(false,j.name,"期目","本期未见于 "+j.missing,j.source,"请检查这些群的导出时间范围和原始标题",j.undatedId);
    foreach(var note in j.problems.Distinct().Where(t=>!t.StartsWith("异文 ")))b.Row(true,j.name,"结构",note,j.source,"请对照原始导出和截图",j.undatedId);
    foreach(var c in j.lines.Where(z=>z.conflict)){
     foreach(var p in c.variants)b.Row(true,j.name,p.key,(p==c.pick?"暂选":"对照")+" · "+c.decision,p.a.input.group+" "+p.pos,p.text,j.undatedId);
    }
   }
   b.Tab(single?"原段":"各群原段","日期与分组|"+(single?"来源":"群")+"|本期起点|段标或署名|原段文字|段落起点|与暂选对比|无期号索引",24,10,28,24,93,29,18,15);
   foreach(var j in issues)foreach(var c in j.lines)foreach(var p in c.variants){
    bool diff=Choice.Canon(p.text)!=Choice.Canon(c.pick.text);
    b.Row(diff,j.name,p.a.input.group,p.a.start,p.key,p.text,p.pos,p==c.pick?"采用":diff?"异文":"相同",j.undatedId);
   }
   b.Tab(single?"全文":"各群全文","日期与分组|"+(single?"来源":"群")+"|起始位置|分段序号|全文（按序直接拼合）|无期号索引",33,10,22,13,100,15);
   foreach(var j in issues)foreach(var a in j.copies.OrderBy(x=>x.input.id)){
    string source=a.Original();int k=0;
    for(int i=0;i<source.Length;){
     int n=Math.Min(31000,source.Length-i);if(n>0&&Char.IsHighSurrogate(source[i+n-1]))n--;
     if(n==0)throw new Exception("检测到不完整的 Unicode 字符。请检查原始文件。");
     b.Row(!a.ended||a.Undated,j.name,a.input.group,a.start,(++k).ToString(),source.Substring(i,n),j.undatedId);
     i+=n;
    }
   }
   b.Tab("导入说明","来源|文件或项目|读取行数|识别篇次|未归期非空行|说明",15,50,14,14,19,79);
   foreach(var f in sources)b.Row(false,f.group,"本地输入 "+f.group,f.n.ToString(),all.Count(t=>t.input==f).ToString(),f.skip.ToString(),demo?"模拟拆分样文，仅演示补段。样文陈述未经核实。":"行号及屏号对应输入。未归期行可能是普通聊天或识别遗漏，原表请保留。");
   b.Row(false,"全文",single?"保留每份原文和起始位置":"按群、按来源位置保留","","","","采集器 TXT 的原文保留换行。非标准导出和 Excel 输入按识别的标题、段落复原。长文请使用编辑栏阅读。");
   b.Row(false,"无期号","日期和分组留空","","","","缺少有效日期的文章按全文逐字比对，内容不同时分开保留。待核索引只用于关联本次结果中的工作表。");
   b.Row(false,"段落","自动识别","","","","根据正文中的段标和署名对齐。同一段标重复时，比较对应内容和出现次数。");
   b.Row(false,"比对","相同日期和分组","","","",(single?"期目中的原文份数包含重复收录。":"期目中的横线表示本次未见记录或未加载该群。")+"异文在核对清单中逐版保留。");
   b.Row(false,"规则","同段异文","","","","对比时折合全半角和部分空白。疑似截断先取包含其他版本的段落，否则"+(single?"优先换行少、较长者。":"优先不同群支持数，平票优先换行少、较长者。同群转发不重复投票。"));
   b.Row(false,"范围","仅处理有标题的文章","","","","同一标题下首段明显不同的内容分开列出。请核对分组、重复段标和暂选文本。");
  }
  using(var w=new StreamWriter(txt,false,new UTF8Encoding(true))){
   if(demo)w.WriteLine("演示用样文 · 模拟三个群各缺不同段落，样文陈述未经核实。\r\n");
   foreach(var j in issues){
    if(j.copies.First().Undated){w.WriteLine(j.copies.First().Original());w.WriteLine();w.WriteLine();continue;}
    w.WriteLine(j.copies.First().title);
    if(j.problems.Count>0)w.WriteLine("〔待核对，见 Excel 核对清单〕");
    foreach(var c in j.lines){w.WriteLine();w.WriteLine(c.pick.text);}
    w.WriteLine();w.WriteLine();
   }
  }
  return "共 "+issues.Count+" 期（含分篇），其中 "+issues.Count(z=>z.problems.Count>0)+" 期有疑点。已生成 Excel 和 TXT。"+(issues.Count==0||sources.Any(z=>z.warnings.Count>0)?" 请查看核对清单。":"");
 }
}
class Window:Form {
 TextBox[] boxes=new TextBox[3]; TextBox original;CheckBox compare;
 Button go,folder;Label status;string last="";bool running;
 Color ink=Color.FromArgb(22,55,66),teal=Color.FromArgb(4,103,96);
 Label TextAt(string s,int x,int y,int w,int h,int size,bool bold=false){
  var t=new Label{Text=s,Left=x,Top=y,Width=w,Height=h,ForeColor=ink,Font=new Font("Microsoft YaHei UI",size,bold?FontStyle.Bold:FontStyle.Regular,GraphicsUnit.Pixel)};Controls.Add(t);return t;
 }
 Button ButtonAt(string s,int x,int y,int width,EventHandler fn){
  var b=new Button{Text=s,Left=x,Top=y,Width=width,Height=40,BackColor=teal,ForeColor=Color.White,FlatStyle=FlatStyle.Flat,Cursor=Cursors.Hand};
  b.FlatAppearance.BorderSize=0;b.Click+=fn;Controls.Add(b);return b;
 }
 TextBox FileRow(string label,int y,List<Control> rows){
  rows.Add(TextAt(label,29,y+7,59,34,17,true));
  var box=new TextBox{Left=96,Top=y+5,Width=453,ReadOnly=true,BackColor=Color.White,BorderStyle=BorderStyle.FixedSingle,AccessibleName=label};
  Controls.Add(box);rows.Add(box);
  rows.Add(ButtonAt("选择文件",562,y-2,99,delegate{
   using(var d=new OpenFileDialog{Filter="微信导出表或文本|*.xlsx;*.txt",Multiselect=false}){
    if(d.ShowDialog()==DialogResult.OK)box.Text=d.FileName;
   }
  }));
  var clear=ButtonAt("清空",668,y-2,56,delegate{box.Clear();});
  clear.BackColor=Color.FromArgb(86,108,116);rows.Add(clear);
  return box;
 }
 public Window(){
  Text="文章归档  ·  汇总与对照";BackColor=Color.FromArgb(248,251,250);ClientSize=new Size(750,516);
  StartPosition=FormStartPosition.CenterScreen;FormBorderStyle=FormBorderStyle.FixedSingle;MaximizeBox=false;
  Font=new Font("Microsoft YaHei UI",15,GraphicsUnit.Pixel);AutoScaleMode=AutoScaleMode.None;
  TextAt(Text,20,20,550,44,27,true);
  compare=new CheckBox{Text="多群对照",Left=611,Top=24,Width=112,Height=32,ForeColor=teal};Controls.Add(compare);
  var hint=TextAt("",28,76,696,36,16);
  var singleRow=new List<Control>();var groupRows=new List<Control>();
  original=FileRow("原文",120,singleRow);
  for(int k=0;k<3;k++)boxes[k]=FileRow("群 "+"ABC"[k],120+60*k,groupRows);
  go=ButtonAt("选择保存位置并汇总",28,310,223,delegate{Start();});
  folder=ButtonAt("打开结果文件夹",267,310,191,delegate{if(Directory.Exists(last))System.Diagnostics.Process.Start("explorer.exe","\""+last+"\"");});folder.Enabled=false;
  status=TextAt("",28,371,694,78,16,true);
  status.Padding=new Padding(9);status.BackColor=Color.FromArgb(226,241,239);
  var footer=TextAt("本机处理  ·  原文件保持不变  ·  结果包含群聊文字，请选择私密目录",28,469,705,32,15);
  Action setMode=delegate{
   bool multi=compare.Checked;
   foreach(var c in singleRow)c.Visible=!multi;
   foreach(var c in groupRows)c.Visible=multi;
   int offset=multi?0:120;
   go.Top=folder.Top=310-offset;status.Top=371-offset;footer.Top=469-offset;
   ClientSize=new Size(750,516-offset);
   hint.Text=(multi?"按群选择 1 至 3 份":"选择一份")+"原文 TXT 或导出表，请确认文件只含待整理的文章。";
   status.Text=Series.Title+"  ·  "+(multi?"同日期、同分组的文章按段标和署名补齐。":"直接整理单份原文，无需指定群标签。")+"请核对异文后再使用汇编稿。";
   last="";folder.Enabled=false;
  };
  compare.CheckedChanged+=delegate{setMode();};setMode();
  FormClosing+=delegate(object s,FormClosingEventArgs e){e.Cancel=running;};
 }
 void Start(){
  string[] paths=compare.Checked?boxes.Select(t=>t.Text).ToArray():new[]{original.Text};
  var valid=paths.Where(s=>s!="").ToArray();
  if(!valid.Any()){status.Text="请先选择原文文件。";return;}
  if(valid.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=valid.Length){status.Text="各群不能使用同一路径。";return;}
  using(var d=new FolderBrowserDialog{Description="选择本地私密目录，将新建带时间的汇总文件夹"}){
   if(d.ShowDialog()!=DialogResult.OK)return;
   if(d.SelectedPath.StartsWith(@"\\")||valid.Any(s=>s.StartsWith(@"\\"))){status.Text="请将数据放在本地目录。";return;}
   last=Path.Combine(d.SelectedPath,(compare.Checked?"三群汇总_":"文章汇总_")+DateTime.Now.ToString("yyyyMMdd_HHmmss_fff"));
  }
  running=true;compare.Enabled=false;foreach(Control b in Controls)if(b is Button)b.Enabled=false;
  var t1=new Thread(delegate(){
   string message;
   try{message=Merge.Run(paths,last,s=>BeginInvoke((Action)(()=>status.Text=s)),false);}
   catch(Exception e){message="处理未完成，勿使用部分结果。"+e.Message;}
   BeginInvoke((Action)(()=>{running=false;compare.Enabled=true;status.Text=message;foreach(Control b in Controls)if(b is Button)b.Enabled=true;folder.Enabled=Directory.Exists(last);}));
  });t1.Start();
 }
 [STAThread] public static void Main(){Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);if(Series.Choose())Application.Run(new Window());}
}
