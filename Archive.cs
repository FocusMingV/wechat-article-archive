using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Automation;
using System.Runtime.InteropServices;
using System.Threading;
using System.Diagnostics;
using System.Windows.Forms;
using System.Drawing;
using System.Linq;
using P=System.Drawing.Point;

static class ArticleText {
 public static string FileName(int? group){
  return group.HasValue?"原文_群"+"ABC"[group.Value]+".txt":"原文.txt";
 }
 public static Regex Start { get { return Series.Heading; } }
 public static string Extract(string raw, bool enforceEnding=true){
  if(string.IsNullOrWhiteSpace(raw)||raw.Length>32000)return null;
  string s=raw.Trim().TrimStart('\ufeff','\u200b','\u200e').TrimStart().TrimEnd('\u200b','\u200e').TrimEnd();
  var m=Start.Match(s);
  if(!m.Success||m.Index!=0||m.NextMatch().Success)return null;
  if(enforceEnding&&Series.Ending.Length>0&&!Series.EndsHere(s))return null;
  return Series.HasStructure(s.Substring(m.Length),m.Groups["first"].Success)?s:null;
 }
 public static string Label(string text){
  var m=Start.Match(text);
  if(!m.Success||!m.Groups["first"].Success)return "原文无期号";
  return m.Groups["first"].Value+(m.Groups["last"].Success?"-"+m.Groups["last"].Value:"");
 }
 public static string Fingerprint(string text){
  // Ignore layout changes, without turning different English words into one word.
  string a=Regex.Replace(text,@"[\u200b\u200e\ufeff]","");
  return Regex.Replace(a,@"\s+"," ").Trim();
 }
 public static string Key(string s){return s.Replace("\r\n","\n").Replace('\r','\n').Trim();}
 public static HashSet<string> Existing(string path){
  var set=new HashSet<string>(StringComparer.Ordinal);
  if(!File.Exists(path))return set;
  var raw=File.ReadAllText(path,new UTF8Encoding(false,true));
  var hits=Start.Matches(raw);
  if(raw.Trim().Length!=0&&(hits.Count==0||raw.Substring(0,hits[0].Index).Trim().Length!=0))throw new Exception("该文件不是本工具生成的原文集，请改选新文件夹。");
  for(int i=0;i<hits.Count;i++){
   int j=hits[i].Index,k=i+1<hits.Count?hits[i+1].Index:raw.Length;
   string s=Extract(raw.Substring(j,k-j).Trim(),false);
   if(s==null)throw new Exception("已有文件含不完整文章，已停止追加。请检查末篇或换新文件夹。");
   set.Add(Key(s));
  }
  return set;
 }
 public static bool Append(string path,HashSet<string> set,string s,HashSet<string> seen=null){
  if(Extract(s)!=s||s==null)throw new Exception("当前文字不符合收录要求。");
  string key=Key(s);if(set.Contains(key))return false;
  string fp=Fingerprint(s);
  if(seen!=null?seen.Contains(fp):set.Any(other=>Fingerprint(other)==fp))return false;
  using(var file=new FileStream(path,FileMode.Append,FileAccess.Write,FileShare.Read))
  using(var w=new StreamWriter(file,new UTF8Encoding(true))){
   if(file.Length>3)w.Write("\r\n\r\n");
   w.Write(s);
  }
  set.Add(key);if(seen!=null)seen.Add(fp);return true;
 }
}

interface IChatPages {
 Target.Page Read(bool single);
 void CheckArea();
 void Scroll(bool down);
 void WaitChecked(int ms);
 bool? TopHint();
}
class Collector {
 // A finite pause schedule only starts when movement stalls. There is no step
 // limit in automatic mode. Re-read after each wait before moving the wheel.
 static readonly int[] pauses={1500,3000,5000,8000,12000,16000};
 readonly IChatPages window;
 readonly string path;
 readonly bool down;
 readonly int? limit;
 readonly string sample;
 public long steps,changes;
 public bool returnTrip=false,backupAlready=false;
 public int firstPassAdded;
 public Action<string> report;
 public int added,total;
 public bool reviewNeeded;
 string earliest="",latestRead="等待首屏";
 string earliestDate="";
 StreamWriter log;
 public Collector(IChatPages surface,string file,bool reverse,int? max,string first){
  window=surface;path=file;down=reverse;limit=max;sample=first;

 }
 public string Summary(){
  return "滚动 "+steps+" 步，变化 "+changes+" 步，新增 "+(added+firstPassAdded)+" 篇，共 "+total+" 篇。"+((down||returnTrip)?(down?"向下 ":"回溯 ")+latestRead+"。":(earliest==""?"":"最早收录 "+earliest+"。"));
 }
 public void NoteIssue(string text){
  var h=ArticleText.Start.Match(text);
  string date=Series.DateKey(h.Groups["first"].Value);
  if(date.Length!=0&&(earliestDate==""||String.CompareOrdinal(date,earliestDate)<0)){
   earliestDate=date;earliest=ArticleText.Label(text);
  }
 }
 void Log(string message){
  if(log==null)return;
  log.WriteLine(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"  "+Summary()+" "+message);
  log.Flush();if(report!=null)report(Summary()+"\r\n"+message);
 }
 Target.Page ValidPage(){
  for(int i=0;;i++){
   window.CheckArea();
   Target.Page p=null;
   try{p=window.Read(false);}catch(ElementNotAvailableException){}
   window.CheckArea();
   if(p!=null&&p.count>0&&p.edge.Length>0)return p;
   if(i==pauses.Length)throw new Exception("消息列表持续为空，已暂停。请检查微信是否仍在加载。");
   Log("消息列表正在刷新，原位等待。");
   window.WaitChecked(pauses[i]);
  }
 }
 public string Run(){
  string dir=Path.GetDirectoryName(path);
  string review=Path.Combine(dir,"核对提示_"+Path.GetFileNameWithoutExtension(path)+".txt");
  string progress=Path.Combine(dir,"进度_"+Path.GetFileNameWithoutExtension(path)+".log");
  using(log=new StreamWriter(new FileStream(progress,FileMode.Append,FileAccess.Write,FileShare.Read),new UTF8Encoding(true))){
   try{
    var set=ArticleText.Existing(path);total=set.Count;
    var seen=new HashSet<string>(set.Select(ArticleText.Fingerprint),StringComparer.Ordinal);
    if((down||returnTrip)&&!backupAlready&&!limit.HasValue&&File.Exists(path)){
     string backup=Path.Combine(dir,"补采备份");Directory.CreateDirectory(backup);
     File.Copy(path,Path.Combine(backup,Path.GetFileNameWithoutExtension(path)+"_"+DateTime.Now.ToString("yyyyMMdd_HHmmss_fff")+".txt"),false);
    }
    foreach(string a in set)NoteIssue(a);
    var flags=File.Exists(review)?new HashSet<string>(File.ReadAllLines(review,Encoding.UTF8)):new HashSet<string>();
    string previous=null;int stalled=0;
    var recent=new Queue<string>();
    bool afterScroll=false,starting=true;
    Log(limit.HasValue?(down?"开始反向复查":"开始分步采集"):down?"开始自动向下补采":returnTrip?"先回到最早位置并同步补采":"开始自动向上采集");
    string result;
    while(true){
     var page=ValidPage();
     if(starting&&!String.IsNullOrEmpty(sample)&&!page.items.Any(t=>ArticleText.Key(t)==ArticleText.Key(sample)))throw new Exception("试读文章已离开当前列表，请重新试读。");
     int before=added;
     if(page.items.Count>0)latestRead=ArticleText.Label(page.items[down?0:page.items.Count-1]);
     foreach(string article in (down?page.items.AsEnumerable().Reverse():page.items))if(ArticleText.Append(path,set,article,seen)){
      if(ArticleText.Label(article)=="原文无期号"){
       string item="已保留原文无期号　"+article.Length+" 字符";
       if(flags.Add(item))File.AppendAllText(review,item+Environment.NewLine,new UTF8Encoding(true));reviewNeeded=true;
      }
      added++;total=set.Count;NoteIssue(article);
     }
     if(page.excluded>0){
      reviewNeeded=true;
      foreach(var flag in page.flags)if(flags.Add(flag))File.AppendAllText(review,flag+Environment.NewLine,new UTF8Encoding(true));
     }
     string signature=page.edge;
     bool newPosition=!recent.Contains(signature)||added!=before;
     if(afterScroll&&signature!=previous)changes++;
     if(newPosition)stalled=0;else if(afterScroll)stalled++;
     previous=signature;
     if(newPosition||afterScroll){
      recent.Enqueue(signature);if(recent.Count>12)recent.Dequeue();
     }
     if(starting||added!=before||(afterScroll&&steps%15==0))Log("后台采集中");
     else if(afterScroll&&report!=null)report(Summary()+"\r\n后台采集中，可最小化本工具。");
     starting=false;
     if(limit.HasValue&&steps>=limit.Value){result=changes==0?"列表未变化，可能已到边界或微信未响应后台滚动。":"已完成指定步数。";break;}
     if(stalled>=2){
      if(stalled>=2+pauses.Length){
       if(!down&&window.TopHint()==true)result="当前列表已到顶部，重试后未加载更早记录。";
       else if(changes==0)result="列表未变化，可能已到边界或微信不支持后台滚动。";
       else result=down?"未加载更新内容，可能已到底或加载停滞。":"多次重试没有进展，可能已到顶或加载停滞。";
       break;
      }
      if(afterScroll){
       int ms=pauses[stalled-2];Log("等待加载，第 "+(stalled-1)+" 次。");
       window.WaitChecked(ms);
       afterScroll=false;
       continue;
      }
     }
     window.Scroll(down);steps++;afterScroll=true;
    }
    if(reviewNeeded)result+=" 有待核对标题。";
    Log(result);return result;
   }catch(Exception ex){Log("停止  "+ex.Message);throw;}
  }
 }
}

class Target : IChatPages {
 [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr c);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern IntPtr FindWindow(string cls,string title);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h,out int id);
 [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr w,uint flags);
 [DllImport("user32.dll")] static extern bool IsIconic(IntPtr w);
 [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr w);
 [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr w);
 [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr w,ref P p);
 [DllImport("user32.dll")] static extern IntPtr ChildWindowFromPointEx(IntPtr w,P p,uint flags);
 [DllImport("user32.dll")] static extern IntPtr SendMessageTimeoutW(IntPtr w,uint msg,UIntPtr wp,IntPtr lp,uint flags,uint timeout,out UIntPtr result);
 public IntPtr handle; public int pid;public string title;
 public Func<bool> cancelled=()=>false;
 public bool fastReturn=false;
 int route; string lastEdge=null; bool sent;
 public string Route {get{return route%3==0?"微信消息区":route%3==1?"微信主窗口":"列表滚动";}}
 const string titleId="content_view.top_content_view.title_h_view.left_v_view.left_content_v_view.left_ui_.big_title_line_h_view.current_chat_name_label";
 const string msgId="chat_message_list";
 const string bubbleId="chat_message_list.qt_scrollarea_viewport.chat_bubble_item_view";
 AutomationElement root,list,header;
 public Target(){
  handle=FindWindow(null,"微信");
  if(handle==IntPtr.Zero)handle=FindWindow(null,"Weixin");
  if(handle==IntPtr.Zero)handle=FindWindow(null,"WeChat");
  if(handle==IntPtr.Zero)throw new Exception("未找到微信主窗口，请在电脑微信主窗口打开目标群。");
  GetWindowThreadProcessId(handle,out pid);
  using(var p=Process.GetProcessById(pid))if(!Regex.IsMatch(p.ProcessName,@"^(Weixin|WeChat)$",RegexOptions.IgnoreCase))throw new Exception("没有找到对应的微信进程。");
  if(IsIconic(handle))throw new Exception("请将微信主窗口从任务栏还原，再试读。");
  root=AutomationElement.FromHandle(handle);
  for(int i=0;i<3;i++){
   list=ById(msgId);header=ById(titleId);
   if(header!=null&&list!=null)break;
   Thread.Sleep(450);
  }
  if(list==null)throw new Exception("未找到微信消息列表。请在微信主窗口打开群，等待加载后再点试读。");
  if(header==null)header=ById("chat_input_field");
  if(header==null||String.IsNullOrWhiteSpace(header.Current.Name))throw new Exception("未读到当前聊天名称，请检查微信主窗口。");
  title=header.Current.Name;
  Verify();
 }
 AutomationElement ById(string id){return root.FindFirst(TreeScope.Descendants,new PropertyCondition(AutomationElement.AutomationIdProperty,id));}
 void Verify(){
  int current; GetWindowThreadProcessId(handle,out current);
  if(current!=pid||IsIconic(handle)||!IsWindowVisible(handle)||!IsWindowEnabled(handle)||header.Current.Name!=title||list.Current.ProcessId!=pid||list.Current.AutomationId!=msgId)
   throw new Exception("群名、窗口或消息列表变化，已停止。");
 }
 public static string ParseItem(string s){
  return ArticleText.Extract(s);
 }
 public static List<string> SplitArticles(string raw){
  var result=new List<string>();
  var hits=ArticleText.Start.Matches(raw);
  if(hits.Count<2||hits.Count>30||hits[0].Index!=0)return result;
  for(int k=0;k<hits.Count;k++){
   int start=hits[k].Index;
   int end=k+1<hits.Count?hits[k+1].Index:raw.Length;
   string article=ParseItem(raw.Substring(start,end-start).Trim());
   if(article==null)return new List<string>();
   result.Add(article);
  }
  result.Reverse();return result;
 }
 public class Page {public List<string> items=new List<string>();public int count,excluded;public List<string> flags=new List<string>(); public string edge="";}
 public Page Read(bool single){
  Verify();
  var page=new Page();
  var req=new CacheRequest();req.Add(AutomationElement.BoundingRectangleProperty);req.Add(AutomationElement.NameProperty);req.Add(AutomationElement.AutomationIdProperty);
  req.TreeScope=TreeScope.Element;req.AutomationElementMode=AutomationElementMode.None;
  AutomationElementCollection messages;
  using(req.Activate())messages=list.FindAll(TreeScope.Children,new PropertyCondition(AutomationElement.ControlTypeProperty,ControlType.ListItem));
  if(messages.Count==0)using(req.Activate())messages=list.FindAll(TreeScope.Descendants,new PropertyCondition(AutomationElement.AutomationIdProperty,bubbleId));
  page.count=messages.Count;
  var edge=new StringBuilder();
  var viewport=list.Current.BoundingRectangle;
  for(int i=messages.Count-1;i>=0;i--){
   var info=messages[i].Cached;
   var raw=info.Name??"";
   var r=info.BoundingRectangle;
   if(i<6||i>=messages.Count-4||(!r.IsEmpty&&r.Bottom>=viewport.Top&&r.Top<=viewport.Bottom))edge.Append(raw.GetHashCode()).Append('/').Append(Math.Round(r.Top/4)).Append('/').Append(Math.Round(r.Height/4)).Append(';');
   if(info.AutomationId!=bubbleId)continue;
   string text=ParseItem(raw);
   if(text!=null){page.items.Add(text);if(single)break;}
   else if(raw.TrimStart().StartsWith(Series.Title,StringComparison.Ordinal)){
    var split=SplitArticles(raw.Trim());
    if(split.Count>0){
     page.items.AddRange(split);
     if(single)break;
     continue;
    }
    page.excluded++;
    page.flags.Add(ArticleText.Label(raw.Trim())+"　"+raw.Length+" 字符　未通过格式检查");
   }
  }
  page.edge=edge.ToString();
  if(!single&&page.count>0&&page.edge.Length>0){
   if(sent&&lastEdge==page.edge)route=(route+1)%3;
   lastEdge=page.edge;sent=false;
  }
  Verify();return page;
 }
 void Guard(){
  if(cancelled())throw new OperationCanceledException("已按要求停止，已写入的文章会保留。");
 }
 public void CheckArea(){
  Guard();Verify();var r=list.Current.BoundingRectangle;
  if(r.IsEmpty||r.Width<100||r.Height<140)throw new Exception("消息区不可用，请还原微信并保持在同一个群。");
 }
 void CheckHandle(IntPtr h){
  int id;
  if(h==IntPtr.Zero||GetWindowThreadProcessId(h,out id)==0||id!=pid||GetAncestor(h,2)!=handle||!IsWindowVisible(h)||!IsWindowEnabled(h))
   throw new Exception("微信窗口已变化，后台滚动已停止。");
 }
 IntPtr Receiver(P pt){
  IntPtr h=handle;
  CheckHandle(h);
  for(int d=0;d<10&&route%3==0;d++){
   P local=pt;
   if(!ScreenToClient(h,ref local))throw new Exception("微信窗口位置不可用。");
   var next=ChildWindowFromPointEx(h,local,7);
   if(next==h||next==IntPtr.Zero)break;
   CheckHandle(next);h=next;
  }
  return h;
 }
 public static IntPtr PackedPoint(P pt){
  if(pt.X<short.MinValue||pt.Y<short.MinValue||pt.X>short.MaxValue||pt.Y>short.MaxValue)
   throw new Exception("请将微信移至主屏幕。");
  return new IntPtr((pt.Y<<16)|(pt.X&65535));
 }
 public static UIntPtr Delta(bool down){return new UIntPtr(unchecked((uint)((down?-120:120)<<16)));}
 public bool? TopHint(){
  CheckArea();object pattern;
  try{
   if(list.TryGetCurrentPattern(ScrollPattern.Pattern,out pattern)){
    var pos=((ScrollPattern)pattern).Current;
    if(pos.VerticallyScrollable&&pos.VerticalScrollPercent>=0)return pos.VerticalScrollPercent<=0.01;
   }
  }catch(InvalidOperationException){}
  return null;
 }
 public void WaitChecked(int ms){
  CheckArea();
  while(ms>0){
   int wait=Math.Min(ms,70);Thread.Sleep(wait);Guard();ms-=wait;
  }
  CheckArea();
 }
 public void Scroll(bool down){
  CheckArea();sent=true;
  if(route%3==2){
   object p;
   try{
    if(list.TryGetCurrentPattern(ScrollPattern.Pattern,out p)&&((ScrollPattern)p).Current.VerticallyScrollable){
     ((ScrollPattern)p).Scroll(ScrollAmount.NoAmount,down?ScrollAmount.SmallIncrement:ScrollAmount.SmallDecrement);
     WaitChecked(520);return;
    }
   }catch(InvalidOperationException){}catch(COMException){}
   route=0;
  }
  var r=list.Current.BoundingRectangle;
  int n=Math.Max(1,Math.Min(7,(int)(r.Height/155)));
  var pt=new P((int)(r.Left+r.Width*.55),(int)(r.Top+r.Height*.45));
  var target=Receiver(pt);
  for(int j=0;j<n;j++){
   Guard();Verify();
   if(list.Current.BoundingRectangle!=r||target!=Receiver(pt))throw new Exception("微信窗口布局变化，请重新试读。");
   UIntPtr response;
   if(SendMessageTimeoutW(target,0x020A,Delta(down),PackedPoint(pt),0x23,800,out response)==IntPtr.Zero)
    throw new Exception("微信没有及时响应后台滚动。请检查微信状态。");
   if(!down&&!fastReturn)Thread.Sleep(75);
  }
  WaitChecked(down||fastReturn?120:470);
 }
}

class Direct:Form {
 ComboBox mode;Label stepLabel;TextBox view;Label status,dirInfo;Button autoBtn,save,stop,probe;volatile bool cancel;ComboBox group;NumericUpDown steps;
 CheckBox compare;
 string dir="",sample;Target verified;bool busy;
 Color teal=Color.FromArgb(0,106,93),ink=Color.FromArgb(25,56,66);
 Label Lab(string s,int x,int y,int w,int h,int size,bool bold=false){
  var l=new Label{Text=s,Left=x,Top=y,Width=w,Height=h,ForeColor=ink,Font=new Font("Microsoft YaHei UI",size,bold?FontStyle.Bold:FontStyle.Regular,GraphicsUnit.Pixel)};
  Controls.Add(l);return l;
 }
 Button Btn(string t,int x,int y,int w,EventHandler fn){
  var b=new Button{Text=t,Left=x,Top=y,Height=40,Width=w,BackColor=teal,ForeColor=Color.White,FlatStyle=FlatStyle.Flat,Cursor=Cursors.Hand};b.FlatAppearance.BorderSize=0;b.Click+=fn;Controls.Add(b);return b;
 }
 string PathFor(){return Path.Combine(dir,ArticleText.FileName(compare.Checked?(int?)group.SelectedIndex:null));}
 void ShowDestination(){
  group.Visible=compare.Checked;
  dirInfo.Left=compare.Checked?395:305;
  dirInfo.Width=745-dirInfo.Left;
  string file=Path.GetFileName(PathFor());
  dirInfo.Text="保存到  "+file+Environment.NewLine+dir;
  if(verified!=null)view.Clear();
  Reset();
  status.Text=Series.Title+"  ·  请试读并核对群名和保存文件。\r\n"+
   (compare.Checked?"续采请保持目录和群标签与上次一致。":"单群保存为 "+file+"。续采带群标签的旧文件，请勾选“多群对照”。");
 }
 void Reset(){verified=null;sample=null;autoBtn.Enabled=probe.Enabled=false;}
 void Toggle(bool on){
  busy=!on;foreach(Control c in Controls)if(!(c is Label))c.Enabled=on;
  stop.Enabled=!on;probe.Enabled=autoBtn.Enabled=on&&verified!=null;save.Enabled=on;
  steps.Enabled=on&&mode.SelectedIndex!=0&&mode.SelectedIndex<3;
 }
 public Direct(){
  ClientSize=new Size(770,632);Text="文章归档  ·  后台直读";FormBorderStyle=FormBorderStyle.FixedSingle;
  StartPosition=FormStartPosition.CenterScreen;MaximizeBox=false;AutoScaleMode=AutoScaleMode.None;
  Font=new Font("Microsoft YaHei UI",15,GraphicsUnit.Pixel);BackColor=Color.FromArgb(248,251,250);
  Lab("文章归档  ·  后台直读",19,16,460,43,26,true);
  Lab("可切换到其他软件。请保持微信在原群，勿最小化微信。",25,68,555,33,16);
  stop=Btn("停止采集",605,59,136,delegate{cancel=true;stop.Enabled=false;status.Text="正在停止…";});
  stop.Enabled=false;stop.BackColor=Color.FromArgb(157,66,45);
  Btn("选择本地目录",26,108,151,delegate{
   using(var d=new FolderBrowserDialog{Description="请选择本地私密目录，不同刊物或不同单群请分开存放。"}){
    if(d.ShowDialog()!=DialogResult.OK)return;
    try{
     if(d.SelectedPath.StartsWith(@"\\")||new DriveInfo(Path.GetPathRoot(d.SelectedPath)).DriveType!=DriveType.Fixed)throw new Exception("请选择本地固定磁盘。");
     dir=d.SelectedPath;ShowDestination();
    }catch(Exception ex){status.Text=ex.Message;}
   }
  });
  compare=new CheckBox{Text="多群对照",Left=193,Top=108,Width=100,Height=40,ForeColor=ink};Controls.Add(compare);
  group=new ComboBox{Left=298,Top=114,Width=83,DropDownStyle=ComboBoxStyle.DropDownList};
  group.Items.AddRange(new string[]{"群A","群B","群C"});group.SelectedIndex=0;Controls.Add(group);
  string local=Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
  dir=String.IsNullOrEmpty(local)?"":Path.Combine(local,"WeChatArticleArchive","原文采集");
  dirInfo=Lab("",305,105,440,48,14);dirInfo.AutoEllipsis=true;dirInfo.UseMnemonic=false;
  Btn("① 试读当前群",26,167,151,delegate{Begin(false);});
  mode=new ComboBox{Left=503,Top=24,Width=238,DropDownStyle=ComboBoxStyle.DropDownList};
  mode.Items.AddRange(new string[]{"自动滚到最早","向上指定步数","向下复查（指定步数）","向下补采到最新","先回到最早，再向下补采"});
  stepLabel=Lab("自动模式 · 不限步数",197,175,217,30,15,true);stepLabel.ForeColor=teal;
  steps=new NumericUpDown{Left=285,Top=173,Width=112,Minimum=1,Maximum=100000,Value=10};
  Controls.Add(steps);steps.BringToFront();Controls.Add(mode);mode.BringToFront();
  autoBtn=Btn("② 开始自动采集",418,167,176,delegate{Begin(true);});
  mode.SelectedIndexChanged+=delegate{
   bool auto=mode.SelectedIndex==0||mode.SelectedIndex>=3;
   steps.Visible=steps.Enabled=!auto;
   stepLabel.Text=auto?"自动模式 · 不限步数":"滚动步数";
   autoBtn.Text=mode.SelectedIndex==4?"② 回溯并向下补采":mode.SelectedIndex==3?"② 开始向下补采":auto?"② 开始自动采集":mode.SelectedIndex==1?"② 向上批量采集":"② 向下复查采集";
  };
  mode.SelectedIndex=0;
  save=Btn("仅保存本篇",605,167,136,delegate{
   try{
    if(dir=="")throw new Exception("请先选择本地目录。");
    Directory.CreateDirectory(dir);var s=ArticleText.Extract(view.Text);if(s==null)throw new Exception("请粘贴包含期号的完整原文。");
    string path=PathFor();var set=ArticleText.Existing(path);bool added=ArticleText.Append(path,set,s);
    status.Text=(added?"已保存至 ":"已有相同原文，未重复写入。")+Path.GetFileName(path)+"，现有 "+set.Count+" 篇。";
   }catch(Exception ex){status.Text=ex.Message;}
  });
  Lab("预览  ·  补采时从当前屏开始，自动备份、去重追加，同期不同正文保留。",26,230,575,29,15,true);
  probe=Btn("后台试滚",605,214,136,delegate{Begin(false,true);});
  view=new TextBox{Left=26,Top=262,Width=715,Height=221,Multiline=true,ScrollBars=ScrollBars.Vertical,MaxLength=32000,BorderStyle=BorderStyle.FixedSingle,BackColor=Color.White};
  Controls.Add(view);view.TextChanged+=delegate{Reset();};
  status=Lab("",26,498,715,76,16,true);
  status.BackColor=Color.FromArgb(223,242,239);status.Padding=new Padding(9);
  Lab("可最小化本工具。点“停止采集”结束，已保存的原文会保留。请将明文存放在本地私密目录。",26,590,733,32,14);
  group.SelectedIndexChanged+=delegate{ShowDestination();};
  compare.CheckedChanged+=delegate{ShowDestination();};
  ShowDestination();FormClosing+=delegate(object s,FormClosingEventArgs e){e.Cancel=busy;};
 }

 void Begin(bool batch,bool test=false){
  if(busy||(test&&verified==null))return;
  cancel=false;
  if(batch&&(dir==""||verified==null)){status.Text="请选择保存目录后试读当前群。";return;}
  if(!batch&&!test){view.Clear();Reset();}
  bool down=mode.SelectedIndex>=2,rewind=mode.SelectedIndex==4;
  int? count=(mode.SelectedIndex==0||mode.SelectedIndex>=3)?(int?)null:(int)steps.Value;
  string path=PathFor();
  if(batch&&down&&!count.HasValue&&!File.Exists(path)){
   status.Text="找不到 "+Path.GetFileName(path)+"。请核对保存目录和多群对照设置。\r\n首次采集请选择“自动滚到最早”。";
   return;
  }
  if(batch&&MessageBox.Show(this,"来源群  "+verified.title+"\r\n目标文件  "+PathFor()+"\r\n"+(count.HasValue?(down?"向下复查 ":"向上采集 ")+count+" 步":rewind?"先向上回溯至起点，再自动向下补采到最新。先备份，再去重追加。":down?"从当前屏向下补采到最新。先备份已有文件，再去重追加。":"自动向上滚动，不限步数。多次重试仍无进展时停止。")+"\r\n后台采集期间可使用其他软件。请勿切换微信聊天或最小化微信。点“停止采集”结束。","核对来源群和保存文件",MessageBoxButtons.OKCancel,MessageBoxIcon.Information,MessageBoxDefaultButton.Button2)!=DialogResult.OK)return;
  if(batch){
   try{Directory.CreateDirectory(dir);}catch(Exception ex){status.Text=ex.Message;return;}

  }
  Toggle(false);
  var timer=new System.Windows.Forms.Timer{Interval=60};
  status.Text=test?"正在试滚，请保持微信在同一群…":batch?"正在后台读取微信消息区。":"正在读取微信主窗口的消息列表…";
  timer.Tick+=delegate{
   timer.Stop();timer.Dispose();
   var th=new Thread(delegate(){
    string result="",match=null;Target window=null;Collector session=null;
    try{
     window=new Target();window.cancelled=()=>cancel;
     if(test){
      if(verified.handle!=window.handle||verified.pid!=window.pid||verified.title!=window.title)throw new Exception("来源群变化，请重新试读。");
      var first=window.Read(false);if(first.count==0)throw new Exception("列表为空，请重新试读。");
      for(int i=0;i<3;i++){
       string route=window.Route;window.Scroll(rewind?false:down);var next=window.Read(false);
       if(next.count>0&&first.edge!=next.edge){result="试滚时列表有变化（"+route+"）。请核对预览，确认后可开始采集。";break;}
      }
      if(result=="")throw new Exception("试滚时列表没有变化，可能已到顶或微信未响应后台滚动。");
     }
     if(!batch){
      var page=window.Read(true);
      match=page.items.FirstOrDefault();
      if(page.count==0)throw new Exception("消息列表为空，请在微信主窗口加载该群后再试。");
      if(match==null){
       match="";result=(test?result+"\r\n":"")+"当前群  "+window.title+"。当前列表没有完整一期。请核对群名，可从这里继续滚动查找。";
      }else
      result=test?result+"\r\n当前群  "+window.title+"　·　试滚未保存文章":"群名  "+window.title+"　·　非空白字符 "+Regex.Replace(match,@"\s","").Length+"　·　尚未保存\r\n请核对文章、群名和保存文件 "+Path.GetFileName(path)+"。";
     }else{
      if(verified.handle!=window.handle||verified.pid!=window.pid||verified.title!=window.title)throw new Exception("不是刚才试读的群，已停止。");
      window.CheckArea();
      Action<string> show=msg=>BeginInvoke((Action)(()=>{if(!cancel)status.Text=msg;}));
      if(rewind){
       window.fastReturn=true;
       session=new Collector(window,path,false,null,sample){report=show,returnTrip=true};
       session.Run();
       window.CheckArea();
      }
      int firstPass=rewind?session.added:0;
      session=new Collector(window,path,down,count,rewind?null:sample){backupAlready=rewind,firstPassAdded=firstPass};
      session.report=show;
      result=session.Run();
     }
    }catch(Exception ex){result=ex.Message;}
    if(session!=null)result=session.Summary()+"\r\n"+result;
    BeginInvoke((Action)(()=>{
     if(match!=null){view.Text=ArticleText.Key(match).Replace("\n","\r\n");sample=match;verified=window;}
     else {Reset();if(batch)view.Clear();}
     Toggle(true);status.Text=result;
    }));
   });th.IsBackground=true;th.SetApartmentState(ApartmentState.MTA);th.Start();
  };timer.Start();
 }
 [STAThread] public static void Main(){
  try{Target.SetProcessDpiAwarenessContext(new IntPtr(-4));}catch(EntryPointNotFoundException){}
  Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);if(Series.Choose())Application.Run(new Direct());
 }
}
