using System;
using System.IO;
using System.Linq;
using System.Globalization;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

public partial class Ledger {
    Button homeButton; DockPanel detail; ScrollViewer home;
    string from="",to="",person="",flag="";long? low=null,high=null;
    bool hasFilter{get{return from+to+person+flag!=""||low.HasValue||high.HasValue;}}
    void ClearFilter(){from=to=person=flag="";low=high=null;}
    bool Pass(Entry x){
        if(from!=""&&string.CompareOrdinal(x.Day,from)<0||to!=""&&string.CompareOrdinal(x.Day,to)>0)return false;
        if(flag!=""&&!x.Badge.Contains(flag))return false;
        if(person!=""&&x.Match(current).IndexOf(person,StringComparison.OrdinalIgnoreCase)<0)return false;
        return new[]{x.Plus,x.Minus}.Any(a=>a>0&&a>=(low??0)&&a<=(high??long.MaxValue));
    }
    static string DateField(string v){
        if(v.Trim()=="")return "";
        DateTime dt;
        if(!DateTime.TryParseExact(v.Trim(),new[]{"yyyy-M-d","yyyy/M/d"},CultureInfo.InvariantCulture,DateTimeStyles.None,out dt))throw new Exception("请按年-月-日填写日期。");
        return dt.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
    }
    void Advanced(){
        var p=new StackPanel();
        var a=Field(from);var b=Field(to);var c=Field(low.HasValue?Money(low.Value):"");var d=Field(high.HasValue?Money(high.Value):"");var who=Field(person);
        var kind=Choice();kind.ItemsSource=new[]{"全部记录","同项","联动","算式"};kind.SelectedIndex=flag==""?0:kind.Items.IndexOf(flag);
        p.Children.Add(Pair(Labelled("开始日期",a),Labelled("结束日期",b)));
        p.Children.Add(Pair(Labelled("最低金额（元）",c),Labelled("最高金额（元）",d)));
        p.Children.Add(Labelled("人员姓名或关键词",who));p.Children.Add(Labelled("记录标记",kind));
        if(Dialog("高级筛选","日期用年-月-日，金额区间含两端。留空不限，筛选将切换到全部月份。",p,a,()=>{
            var start=DateField(a.Text);var end=DateField(b.Text);
            long? min=c.Text.Trim()==""?(long?)null:Entry.Cash(c.Text),max=d.Text.Trim()==""?(long?)null:Entry.Cash(d.Text);
            if(end!=""&&string.CompareOrdinal(start,end)>0||min>max)throw new Exception("请检查区间起止顺序。");
            from=start;to=end;low=min;high=max;person=who.Text.Trim();flag=kind.SelectedIndex==0?"":kind.SelectedItem.ToString();
        },"筛选")){period.SelectedIndex=0;Filter();}
    }
    static Grid Row(string[] words,SortHeaders headers=null){
        bool head=headers!=null;
        var g=new Grid{Height=head?35:43,Background=ColorOf(head?"#EAF0F1":White)};
        for(int i=0;i<words.Length;i++){
            g.ColumnDefinitions.Add(new ColumnDefinition{Width=new GridLength(i==0?1.75:i==1?0.62:1,GridUnitType.Star)});
            if(head){
                var button=headers.Add(words[i],words[i],i!=0);
                Grid.SetColumn(button,i);g.Children.Add(button);continue;
            }
            string color=i==0||i==2?Green:i==3?Red:Ink;
            var text=Txt(words[i],14,color,i==4);text.ToolTip=words[i];text.Margin=M(10,0,10);text.TextAlignment=i==0?TextAlignment.Left:TextAlignment.Right;Grid.SetColumn(text,i);g.Children.Add(text);
        }return g;
    }
    static DockPanel Banner(string title,Button b=null){
        var p=new DockPanel{Margin=M(0,0,0,10)};
        if(b!=null)DockIt(p,b,Dock.Right);
        p.Children.Add(Txt(title,17,Ink,true));return p;
    }
    static void AddPanel(StackPanel p,UIElement inner){
        var card=Box(inner,White,15,10);card.Margin=M(0,0,0,13);p.Children.Add(card);
    }
    void Home(){
        Select(-1);
        foreach(Button btn in tabs.Children){btn.Background=ColorOf("#123739");btn.BorderBrush=btn.Background;var l=(DockPanel)btn.Content;((TextBlock)l.Children[1]).Foreground=Brushes.White;}
        homeButton.Background=ColorOf("#D7F5E9");homeButton.Foreground=ColorOf("#104D43");
        detail.Visibility=Visibility.Collapsed;home.Visibility=Visibility.Visible;
        var p=new StackPanel();home.Content=p;home.ScrollToTop();
        var top=new DockPanel{Margin=M(0,0,0,15)};var controls=Line();
        controls.Children.Add(Btn("余额历史",History));Gap(controls,Btn("更新账户余额",BalanceDialog,Green,White));DockIt(top,controls,Dock.Right);
        var title=new StackPanel();title.Children.Add(Txt("财务总览",25,Ink,true));
        var data=sheets.ToDictionary(s=>s.Id,s=>book.Rows(s));
        var history=book.History();var last=history.FirstOrDefault()??new[]{"未填写","0","0","0"};var values=last.Skip(1).Select(decimal.Parse).ToArray();
        var included=sheets.Where(s=>s.InTotal).ToList();
        decimal actual=values.Sum(),expected=included.Sum(s=>data[s.Id].Sum(x=>(decimal)x.Plus-x.Minus));
        var line=Txt("共 "+data.Values.Sum(x=>x.Count)+" 笔    /    "+included.Count+" 张表计入对账    /    金额单位为元",13,Gray);
        line.Margin=M(0,5);title.Children.Add(line);top.Children.Add(title);p.Children.Add(top);
        var metrics=new UniformGrid{Columns=3,Rows=1,Margin=M(0,0,-12,14)};
        TextBlock a,b,c;
        metrics.Children.Add(Metric("账户余额合计",Green,"#DDF2EA",out a));metrics.Children.Add(Metric("账面结余合计","#284D72","#E4EDF8",out b));metrics.Children.Add(Metric("差额   /   账户减账面",Red,"#FCEDE5",out c));
        a.Text=history.Count==0?"未填写":Money(actual);b.Text=included.Count>0?Money(expected):"未选账本";c.Text=history.Count>0&&included.Count>0?Money(actual-expected):"—";p.Children.Add(metrics);
        var list=new StackPanel();list.Children.Add(Banner("各表收支"));
        string[] labels={"账本","笔数","收入","支出","结余","对账方式"};
        var summary=sheets.Select(s=>{
            var records=data[s.Id];
            decimal income=records.Sum(x=>(decimal)x.Plus),expense=records.Sum(x=>(decimal)x.Minus);
            string mode=s.InTotal?"计入":s.Trip?"预付独立":"独立";
            return new {Sheet=s,Keys=new IComparable[]{s.Name,records.Count,income,expense,income-expense,mode},
                Cells=new[]{s.Name,records.Count.ToString(),Money(income),Money(expense),Money(income-expense),mode}};
        }).ToList();
        var body=new StackPanel();
        Action draw=()=>{
            body.Children.Clear();
            int index=Array.IndexOf(labels,summarySort.Key);
            var ordered=index<0?summary.AsEnumerable():Ordered(summary,x=>x.Keys[index],summarySort.Desc);
            foreach(var row in ordered){
                var s=row.Sheet;var item=Row(row.Cells);
                item.Cursor=System.Windows.Input.Cursors.Hand;item.MouseLeftButtonUp+=(o,e)=>Try(()=>Select(s.Id));
                item.MouseEnter+=(o,e)=>item.Background=ColorOf(Light);item.MouseLeave+=(o,e)=>item.Background=Brushes.White;
                body.Children.Add(item);
            }
        };
        list.Children.Add(Row(labels,new SortHeaders(summarySort,draw)));
        list.Children.Add(body);draw();
        AddPanel(p,list);
        var bal=new StackPanel();var head=new DockPanel{Margin=M(0,0,0,10)};var dt=Txt("余额日期    "+last[0],13,Gray);DockIt(head,dt,Dock.Right);head.Children.Add(Txt("资金账户",17,Ink,true));bal.Children.Add(head);
        var trio=new UniformGrid{Rows=1,Columns=3};
        for(int i=0;i<3;i++){var block=Line();block.Children.Add(Txt(new[]{"微信","支付宝","银行卡"}[i],14,Gray));Gap(block,Txt(history.Count==0?"—":Money(values[i]),17,Ink,true),12);trio.Children.Add(block);}
        bal.Children.Add(trio);
        var tip=Txt("账户余额由你手动填写。对账前，请确认余额和明细的截止日期一致。",13,Gray);tip.Margin=M(0,9);tip.TextWrapping=TextWrapping.Wrap;bal.Children.Add(tip);
        AddPanel(p,bal);
        var review=new StackPanel();review.Children.Add(Banner("核对提示"));
        string hint=history.Count==0?"点击「更新账户余额」填写实际余额，即可与账面结余核对。"
            :included.Count==0?"请在表格设置中选择需要计入对账的收支表。"
            :actual==expected?"账户余额与纳入对账的账面结余一致。"
            :"账户余额比账面结余"+(actual>expected?"多 ":"少 ")+Money(Math.Abs(actual-expected))+" 元，请核对余额日期和明细。";
        var info=Txt(hint,13,Gray);info.TextWrapping=TextWrapping.Wrap;review.Children.Add(info);
        var pairCount=data.Where(k=>sheets.First(t=>t.Id==k.Key).Trip).Sum(k=>k.Value.Count(x=>x.Link!=""));
        var tip2=Txt("已关联 "+pairCount+" 笔预付车费。车费表独立计算可用余额，避免重复计入经费。",13,Gray);tip2.Margin=M(0,6);review.Children.Add(tip2);
        foreach(var s in sheets){
            int count=data[s.Id].GroupBy(r=>r.Match(s)).Count(g=>g.Count()>1);if(count==0)continue;
            var button=Btn(s.Name+" 有 "+count+" 组相同明细，查看记录  ›",()=>{Select(s.Id);flag="同项";Filter();},"#FFF2E1","#91511D");
            button.Margin=M(0,10);button.HorizontalAlignment=HorizontalAlignment.Left;review.Children.Add(button);
        }
        AddPanel(p,review);
    }
    void BalanceDialog(){
        var rec=book.History().FirstOrDefault()??new[]{"","0","0","0"};var p=new StackPanel();
        var date=Field(DateTime.Today.ToString("yyyy-MM-dd"));p.Children.Add(Labelled("余额日期",date));
        var boxes=rec.Skip(1).Select(x=>Field(Money(long.Parse(x)))).ToArray();
        for(int i=0;i<3;i++)p.Children.Add(Labelled(new[]{"微信","支付宝","银行卡"}[i]+"（元）",boxes[i]));
        if(Dialog("更新账户余额","记录三个账户在同一日期的余额。保留历史，不新增收支。",p,date,()=>{
            var day=DateField(date.Text);if(day==""||boxes.Any(x=>string.IsNullOrWhiteSpace(x.Text)))throw new Exception("请完整填写余额和日期。");
            var v=boxes.Select(x=>Entry.Cash(x.Text)).ToArray();book.Snapshot(day,v[0],v[1],v[2]);
        }))Home();
    }
    void History(){
        var p=new StackPanel();
        var history=book.History();
        if(history.Count==0)p.Children.Add(Txt("尚未填写账户余额。",14,Gray));
        foreach(var r in history){
            var v=r.Skip(1).Select(x=>decimal.Parse(x)).ToArray();
            var box=new StackPanel();box.Children.Add(Txt(r[0]+"    合计 "+Money(v.Sum())+" 元",15,Green,true));
            var summary=Txt("微信 "+Money(v[0])+"    支付宝 "+Money(v[1])+"    银行卡 "+Money(v[2]),13,Ink);summary.TextWrapping=TextWrapping.Wrap;box.Children.Add(summary);
            var item=Box(box,"#F4F7F8",12);item.Margin=M(0,0,10,8);p.Children.Add(item);
        }
        var scroll=new ScrollViewer{Content=p,MaxHeight=330,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};
        Dialog("余额历史","按录入顺序排列，总览使用最近一次录入的余额。",scroll,scroll,()=>{},"关闭");
    }
}
