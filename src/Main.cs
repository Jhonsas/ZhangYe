using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Data;
using System.Windows.Markup;
using Microsoft.Win32;
using System.Reflection;

[assembly:AssemblyTitle("账页 · 本地多表账本")]
[assembly:AssemblyVersion("2.1.0.0")]
public partial class Ledger:Window {
    const string Green="#087768", Ink="#142F39", Gray="#60757E", Light="#E9F6F2", White="#FFFFFF", Red="#B94D35";
    Book book; Sheet current; List<Entry> entries=new List<Entry>();List<Sheet> sheets;
    StackPanel tabs=new StackPanel();TextBlock heading,caption,totalIn,totalOut,net,foot,empty;
    DataGrid table;TextBox query;ComboBox period;bool loading;
    Button edit,remove;
    static Brush ColorOf(string c){return (Brush)new BrushConverter().ConvertFromString(c);}
    static Thickness M(double x,double y=0,double r=0,double b=0){return new Thickness(x,y,r,b);}
    static TextBlock Txt(string s,double size=14,string color=Ink,bool bold=false){
        return new TextBlock{Text=s,FontSize=size,FontWeight=bold?FontWeights.SemiBold:FontWeights.Normal,Foreground=ColorOf(color),VerticalAlignment=VerticalAlignment.Center,TextTrimming=TextTrimming.CharacterEllipsis};
    }
    static StackPanel Line(){return new StackPanel{Orientation=Orientation.Horizontal,VerticalAlignment=VerticalAlignment.Center};}
    static void DockIt(DockPanel p,UIElement o,Dock d=Dock.Top){DockPanel.SetDock(o,d);p.Children.Add(o);}
    static Border Box(UIElement inner,string color,int padding=0,int radius=7){return new Border{Child=inner,Background=ColorOf(color),CornerRadius=new CornerRadius(radius),Padding=new Thickness(padding)};}
    static void Alert(string msg){MessageBox.Show(msg,"账页",MessageBoxButton.OK,MessageBoxImage.Information);}
    static bool Ask(string msg){return MessageBox.Show(msg,"账页",MessageBoxButton.YesNo,MessageBoxImage.Question,MessageBoxResult.No)==MessageBoxResult.Yes;}
    static void Try(Action a){try{a();}catch(Exception e){Alert(e.Message);}}
    static ControlTemplate buttonTemplate=(ControlTemplate)XamlReader.Parse(@"<ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' TargetType='Button'><Border Name='b' Background='{TemplateBinding Background}' BorderThickness='{TemplateBinding BorderThickness}' BorderBrush='{TemplateBinding BorderBrush}' CornerRadius='6' Padding='{TemplateBinding Padding}'><ContentPresenter VerticalAlignment='Center' HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}'/></Border><ControlTemplate.Triggers><Trigger Property='IsMouseOver' Value='True'><Setter TargetName='b' Property='Opacity' Value='0.76'/></Trigger><Trigger Property='IsPressed' Value='True'><Setter TargetName='b' Property='Opacity' Value='0.5'/></Trigger><Trigger Property='IsKeyboardFocused' Value='True'><Setter TargetName='b' Property='BorderBrush' Value='#51C6AB'/></Trigger><Trigger Property='IsEnabled' Value='False'><Setter TargetName='b' Property='Opacity' Value='0.45'/></Trigger></ControlTemplate.Triggers></ControlTemplate>");
    static Button Btn(string text,Action act,string bg=White,string fg=Ink){
        var b=new Button{Template=buttonTemplate,Content=text,FontSize=14,Cursor=Cursors.Hand,Background=ColorOf(bg),Foreground=ColorOf(fg),BorderBrush=ColorOf(bg==White?"#D8E2E4":bg),BorderThickness=new Thickness(1),Padding=M(13,0,13),Height=36,VerticalAlignment=VerticalAlignment.Center};
        b.Click+=(o,e)=>Try(act);return b;
    }
    static TextBox Field(string text=""){return new TextBox{Text=text,FontSize=14,Padding=M(9,0,9),Height=36,VerticalContentAlignment=VerticalAlignment.Center,BorderBrush=ColorOf("#C8D6D9"),Foreground=ColorOf(Ink)};}
    static ComboBox Choice(){return new ComboBox{Height=36,FontSize=14,Padding=M(9,0,6),VerticalContentAlignment=VerticalAlignment.Center,BorderBrush=ColorOf("#C8D6D9"),Background=Brushes.White};}
    static void Gap(Panel p,FrameworkElement item,double gap=9){item.Margin=M(gap);p.Children.Add(item);}
    Border Metric(string label,string color,string bg,out TextBlock val){
        var stack=new StackPanel();stack.Children.Add(Txt(label,13,color));val=Txt("0.00",25,color,true);val.Margin=M(0,5);
        stack.Children.Add(new Viewbox{StretchDirection=StretchDirection.DownOnly,HorizontalAlignment=HorizontalAlignment.Left,Child=val,Height=39});
        var b=Box(stack,bg,16,9);b.Margin=M(0,0,12);return b;
    }
    void Build(){
        Title="账页 2.1.0   ·   本地多表账本";FontFamily=new FontFamily("Microsoft YaHei UI");FontSize=14;Foreground=ColorOf(Ink);Background=ColorOf("#F4F7F8");WindowStartupLocation=WindowStartupLocation.CenterScreen;
        var area=SystemParameters.WorkArea; Width=Math.Min(area.Width,1210); Height=Math.Min(area.Height,790);MinWidth=Math.Min(960,area.Width);MinHeight=Math.Min(590,area.Height);
        UseLayoutRounding=true;TextOptions.SetTextFormattingMode(this,TextFormattingMode.Display);
        var root=new DockPanel{Background=Background};Content=root;
        var left=new DockPanel{Width=212,Background=ColorOf("#123739"),LastChildFill=true};DockIt(root,left,Dock.Left);
        var logo=Line();logo.Margin=M(18,24,0,28);var mark=new StackPanel();
        foreach(int v in new[]{18,13,18})mark.Children.Add(new Border{Width=v,Height=2,CornerRadius=new CornerRadius(1),HorizontalAlignment=HorizontalAlignment.Left,Background=ColorOf("#103839"),Margin=M(0,1.8,0,1.8)});
        logo.Children.Add(Box(mark,"#88E0C1",9,9));Gap(logo,Txt("账页",23,White,true),11);DockIt(left,logo);
        homeButton=Btn("财务总览",Home,"#235250",White);homeButton.Margin=M(12,0,12,17);homeButton.Height=42;DockIt(left,homeButton);
        var label=Txt("我的表格",13,"#AED0C9");label.Margin=M(20,0,0,12);DockIt(left,label);
        var bottom=new StackPanel{Margin=M(13,14,13,21)};
        var add=Btn("＋  新增表格",()=>SheetDialog(null),"#235250","#D8FFF0");bottom.Children.Add(add);
        var rule=new Border{Background=ColorOf("#345756"),Height=1,Margin=M(2,22,2,12)};bottom.Children.Add(rule);
        foreach(var action in new[]{Btn("导出全部表格  .xlsx",Export,"#123739",White),Btn("备份账本",Backup,"#123739",White),Btn("数据位置与帮助",Help,"#123739","#C3DCD8")}){action.HorizontalContentAlignment=HorizontalAlignment.Left;action.Padding=M(8);bottom.Children.Add(action);}
        DockIt(left,bottom,Dock.Bottom);
        left.Children.Add(new ScrollViewer{Content=tabs,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=M(10,0,10)});
        var holder=new Grid();root.Children.Add(holder);
        var main=detail=new DockPanel{Margin=M(22,20,22,16)};holder.Children.Add(main);
        home=new ScrollViewer{VerticalScrollBarVisibility=ScrollBarVisibility.Auto,Margin=M(24,20,21,15)};holder.Children.Add(home);
        var title=new DockPanel{Margin=M(0,0,0,19)};var commands=Line();
        commands.Children.Add(Btn("表格设置",Settings));Gap(commands,Btn("字段管理",ColumnsDialog));Gap(commands,Btn("导入 Excel",Import));Gap(commands,Btn("导出本表",ExportCurrent));Gap(commands,Btn("＋  记一笔",()=>Record(null),Green,White));
        DockIt(title,commands,Dock.Right);var titles=new StackPanel();
        heading=Txt("",25,Ink,true);caption=Txt("",12,Gray);caption.Margin=M(0,4);
        titles.Children.Add(heading);titles.Children.Add(caption);title.Children.Add(titles);DockIt(main,title);
        var cards=new UniformGrid{Rows=1,Columns=3,Margin=M(0,0,-12,18)};
        cards.Children.Add(Metric("收入合计   / 元","#096955","#DDF2EA",out totalIn));cards.Children.Add(Metric("支出合计   / 元",Red,"#FCEDE5",out totalOut));cards.Children.Add(Metric("收支结余   / 元","#284D72","#E4EDF8",out net));DockIt(main,cards);
        var pane=new DockPanel();main.Children.Add(Box(pane,White,0,10));
        var tools=new DockPanel{Margin=M(15,14,15,14)};
        var controls=Line();edit=Btn("编辑",Edit);remove=Btn("删除",Delete,White,Red);controls.Children.Add(edit);Gap(controls,remove);DockIt(tools,controls,Dock.Right);
        var filters=Line();period=Choice();period.Width=126;period.SelectionChanged+=(o,e)=>Filter();
        filters.Children.Add(period);Gap(filters,Txt("搜索",13,Gray),14);query=Field();query.Width=128;query.ToolTip="搜索人员、内容、地点、备注、附件名和自定义字段";query.TextChanged+=(o,e)=>Filter();Gap(filters,query);
        Gap(filters,Btn("筛选",Advanced));Gap(filters,Btn("重置",Reset));tools.Children.Add(filters);DockIt(pane,tools);
        var status=new DockPanel{Margin=M(16,12,16,12)};DockIt(status,Txt("双击编辑    ·    Ctrl + N  记一笔",12,Gray),Dock.Right);foot=Txt("",12,Gray);status.Children.Add(foot);DockIt(pane,status,Dock.Bottom);
        var center=new Grid();pane.Children.Add(center);
        table=new DataGrid{AutoGenerateColumns=false,CanUserAddRows=false,CanUserDeleteRows=false,CanUserReorderColumns=false,CanUserSortColumns=false,IsReadOnly=true,SelectionMode=DataGridSelectionMode.Single,SelectionUnit=DataGridSelectionUnit.FullRow,HeadersVisibility=DataGridHeadersVisibility.Column,MinRowHeight=43,RowHeight=double.NaN,ColumnHeaderHeight=40,BorderThickness=new Thickness(0),GridLinesVisibility=DataGridGridLinesVisibility.Horizontal,HorizontalGridLinesBrush=ColorOf("#E9EFF0"),Background=Brushes.White,RowBackground=Brushes.White,AlternatingRowBackground=ColorOf("#FAFCFC"),Foreground=ColorOf(Ink),FontSize=14};
        var header=new Style(typeof(DataGridColumnHeader));header.Setters.Add(new Setter(Control.BackgroundProperty,ColorOf("#EAF0F1")));header.Setters.Add(new Setter(Control.ForegroundProperty,ColorOf("#45616B")));header.Setters.Add(new Setter(Control.PaddingProperty,new Thickness(0)));
        header.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty,HorizontalAlignment.Stretch));
        header.Setters.Add(new Setter(Control.VerticalContentAlignmentProperty,VerticalAlignment.Stretch));
        header.Setters.Add(new Setter(Control.FontSizeProperty,13d));header.Setters.Add(new Setter(Control.FontWeightProperty,FontWeights.SemiBold));table.ColumnHeaderStyle=header;
        table.Resources[SystemColors.HighlightBrushKey]=ColorOf("#CEEDE5");table.Resources[SystemColors.HighlightTextBrushKey]=ColorOf(Ink);
        table.Resources[SystemColors.InactiveSelectionHighlightBrushKey]=ColorOf("#DFEFEF");table.Resources[SystemColors.InactiveSelectionHighlightTextBrushKey]=ColorOf(Ink);
        table.MouseDoubleClick+=(o,e)=>{if(ItemsControl.ContainerFromElement(table,(DependencyObject)e.OriginalSource) is DataGridRow)Try(Edit);};
        table.SelectionChanged+=(o,e)=>{remove.IsEnabled=edit.IsEnabled=table.SelectedItem!=null;};
        table.SizeChanged+=(o,e)=>FitGrid();center.Children.Add(table);empty=Txt("",15,Gray);empty.HorizontalAlignment=HorizontalAlignment.Center;empty.IsHitTestVisible=false;center.Children.Add(empty);
        PreviewKeyDown+=(o,e)=>{if(home.IsVisible)return;if(Keyboard.Modifiers==ModifierKeys.Control&&e.Key==Key.N){e.Handled=true;Try(()=>Record(null));}if(Keyboard.Modifiers==ModifierKeys.Control&&e.Key==Key.F){e.Handled=true;query.Focus();query.SelectAll();}};
    }
    void Col(string label,string path,double width,string color=Ink,bool money=false){
        var style=new Style(typeof(TextBlock));if(!money&&label!="日期"&&label!="时间")style.Setters.Add(new Setter(TextBlock.TextWrappingProperty,TextWrapping.Wrap));style.Setters.Add(new Setter(FrameworkElement.VerticalAlignmentProperty,VerticalAlignment.Center));style.Setters.Add(new Setter(FrameworkElement.MarginProperty,M(9,5,9)));style.Setters.Add(new Setter(TextBlock.TextTrimmingProperty,TextTrimming.CharacterEllipsis));style.Setters.Add(new Setter(TextBlock.ForegroundProperty,ColorOf(color)));style.Setters.Add(new Setter(FrameworkElement.ToolTipProperty,new Binding(path)));
        if(money){style.Setters.Add(new Setter(TextBlock.TextAlignmentProperty,TextAlignment.Right));style.Setters.Add(new Setter(TextBlock.FontWeightProperty,FontWeights.SemiBold));}
        table.Columns.Add(new DataGridTextColumn{Header=detailHeaders.Add(path=="Badge"?BadgeKey:label,label,money),Binding=new Binding(path),ElementStyle=style,MinWidth=width>10?width:label=="内容"?190:label=="备注"?120:90,Width=width>10?new DataGridLength(width):new DataGridLength(width,DataGridLengthUnitType.Star)});
    }
    void Select(long id=0){
        home.Visibility=Visibility.Collapsed;detail.Visibility=Visibility.Visible;homeButton.Background=ColorOf("#235250");homeButton.Foreground=Brushes.White;
        sheets=book.Sheets();current=sheets.FirstOrDefault(x=>x.Id==id)??sheets.First();tabs.Children.Clear();
        foreach(var s in sheets){
            bool on=current.Id==s.Id&&id!=-1;
            var t=Btn("",()=>Select(s.Id),on&&id!=-1?"#D7F5E9":"#123739");t.Height=44;t.HorizontalContentAlignment=HorizontalAlignment.Stretch;t.Padding=M(10);t.Margin=M(0,0,0,4);
            var l=new DockPanel();var tag=Txt(s.Trip?"车":"账",12,on?Green:"#ABD2C9",true);tag.HorizontalAlignment=HorizontalAlignment.Center;
            var icon=Box(tag,on?"#F4FFFB":"#294F4F",0,5);icon.Height=icon.Width=24;icon.Margin=M(0,0,9);DockIt(l,icon,Dock.Left);
            l.Children.Add(Txt(s.Name,s.Name.Length>=10?13:14,on?"#104D43":"#ECF5F2",on));t.Content=l;t.ToolTip=s.Name;tabs.Children.Add(t);
        }
        heading.Text=current.Name;heading.ToolTip=current.Name;caption.Text=current.Kind+"    /    本地自动保存";table.Columns.Clear();
        if(!sheetSorts.TryGetValue(current.Id,out activeSort))sheetSorts[current.Id]=activeSort=new SortState();
        if(activeSort.Key!=BadgeKey && !current.Order.Contains(activeSort.Key))activeSort.Key=null;
        detailHeaders=new SortHeaders(activeSort,SortDetail);
        foreach(string name in current.Order){
            int idx=Array.IndexOf(current.Order,name);
            bool plus=name=="收入",minus=name=="支出";
            double w=name=="日期"?112:name=="时间"?82:plus||minus?114:name=="内容"?2.2:name=="备注"?1.4:1;
            Col(name,"Fields["+idx+"]",w,plus?Green:minus?Red:Ink,plus||minus);
        }
        Col("标记","Badge",96,Gray);
        FitGrid();ClearFilter();Refresh(true);
    }
    void FitGrid(){
        if(table==null||table.ActualWidth<=0||current==null||table.Columns.Count!=current.Order.Length+1)return;
        double avail=table.ActualWidth-22;
        double sizes=0;
        for(int i=0;i<table.Columns.Count;i++){
            var col=table.Columns[i];var key=i<current.Order.Length?current.Order[i]:"标记";
            if(key=="内容"||key=="备注"){sizes+=key=="内容"?2.6:1.3;continue;}
            double fixedWidth=key=="日期"?112:key=="时间"?78:key=="标记"?86:key=="收入"||key=="支出"?114:key=="出发地"||key=="目的地"?92:135;
            if(current.Trip){
                if(key=="收入"||key=="支出")fixedWidth=102;
                if(key=="时间")fixedWidth=68;
                if(key=="标记")fixedWidth=76;
                if(key=="出发地"||key=="目的地")fixedWidth=82;
            }
            col.MinWidth=fixedWidth;col.Width=new DataGridLength(fixedWidth);avail-=fixedWidth;
        }
        for(int i=0;i<current.Order.Length;i++){
            var key=current.Order[i];if(key=="内容"||key=="备注"){
                var c=table.Columns[i];if(current.Trip)c.MinWidth=key=="内容"?165:100;c.Width=new DataGridLength(Math.Floor(Math.Max(c.MinWidth,avail*(key=="内容"?2.6:1.3)/sizes)));
            }
        }
    }
    void Reset(){activeSort.Key=null;detailHeaders.Update();ClearFilter();query.Clear();period.SelectedIndex=0;Filter();}
    void Refresh(bool reset=false){
        entries=book.Rows(current);
        var keys=entries.GroupBy(r=>r.Match(current)).Where(g=>g.Count()>1).Select(g=>g.Key).ToList();
        foreach(var r in entries){
            r.Fields=r.Full(current);
            if(r.Files.Count>0){
                int note=Array.IndexOf(current.Order,"备注");
                r.Fields[note]=(r.Fields[note]==""?"":r.Fields[note]+"  ")+"〔附件 "+r.Files.Count+"〕";
            }
            r.Badge=string.Join(" ",new[]{r.Link==""?"":"联动",r.InCalc+r.OutCalc==""?"":"算式",keys.Contains(r.Match(current))?"同项":""}.Where(v=>v!=""));
        }
        loading=true;string old=period.SelectedItem as string;
        var items=new List<string>{"全部月份"};items.AddRange(entries.Select(x=>x.Day.Substring(0,7)).Distinct());period.ItemsSource=items;period.SelectedIndex=reset?0:Math.Max(0,items.IndexOf(old));if(reset)query.Clear();loading=false;Filter();
    }
    static string Money(decimal x){return (x/100m).ToString("N2",CultureInfo.InvariantCulture);}
    void Filter(){
        if(loading||current==null)return;
        string month=period.SelectedIndex>0?(string)period.SelectedItem:"";string q=query.Text.Trim();
        var shown=entries.Where(x=>Pass(x)&&x.Day.StartsWith(month)&&(q==""||x.Match(current).IndexOf(q,StringComparison.OrdinalIgnoreCase)>=0||x.Files.Any(f=>f.Name.IndexOf(q,StringComparison.OrdinalIgnoreCase)>=0))).ToList();
        table.ItemsSource=SortEntries(shown);remove.IsEnabled=edit.IsEnabled=false;
        decimal a=shown.Sum(x=>(decimal)x.Plus),b=shown.Sum(x=>(decimal)x.Minus);
        totalIn.Text=Money(a);totalOut.Text=Money(b);net.Text=Money(a-b);
        empty.Text=entries.Count==0?"暂无记录，点击右上角「记一笔」或导入 Excel":"未找到记录，请调整筛选条件";empty.Visibility=shown.Count==0?Visibility.Visible:Visibility.Collapsed;
        caption.Text=current.Kind+"    /    "+(current.InTotal?"计入资金对账":"独立核算")+"    /    "+(hasFilter?"高级筛选已开启":"本地自动保存");
        foot.Text=(month==""&&q==""&&!hasFilter?"全表共 "+shown.Count+" 笔":"筛选结果 "+shown.Count+" / "+entries.Count+" 笔")+"    ·    仅汇总当前显示的记录";
    }
    public Ledger(Book b){book=b;Build();Select();Home();}
    void Help(){Alert("账本文件\n"+book.FileName+"\n\n账本和附件保存在本机。账户余额需手动更新。每张表独立核算，筛选后金额随之变化。“导出本表”只导出当前工作表。备注可添加多个文件，Excel 仅列出附件名，完整备份含附件。\n\n备份时请选择其他文件夹或移动硬盘。如需恢复，请关闭软件，保留原文件副本，再用备份替换上述文件。\n\n单击列名升序，再次单击降序。重置可恢复原顺序。\n\nCtrl + N  新增记录       Ctrl + F  搜索");}
    void Backup(){
        var dlg=new SaveFileDialog{Filter="账页备份 (*.sqlite)|*.sqlite",FileName="账页备份-"+DateTime.Now.ToString("yyyyMMdd-HHmmss")+".sqlite"};
        if(dlg.ShowDialog(this)==true){if(File.Exists(dlg.FileName))throw new Exception("请使用新文件名，以免覆盖已有备份。");book.Backup(dlg.FileName);Alert("已备份全部表格和附件。");}
    }
    void ExportCurrent(){
        var visible=table.Items.Cast<Entry>().ToList();
        bool filtered=hasFilter||query.Text.Trim()!=""||period.SelectedIndex>0;
        if(filtered){
            var scope=Choice();
            scope.Items.Add("整张表（"+entries.Count+" 笔）");
            scope.Items.Add("当前筛选结果（"+visible.Count+" 笔）");
            scope.SelectedIndex=0;
            if(!Dialog("导出本表","仅导出「"+current.Name+"」，保留当前排序。Excel 中仅列出附件文件名。",
                Labelled("导出范围",scope),scope,()=>{},"下一步"))return;
            if(scope.SelectedIndex==0)visible=SortEntries(entries.ToList());
        }
        string name=string.Concat(current.Name.Select(c=>System.IO.Path.GetInvalidFileNameChars().Contains(c)?'_':c));
        var dlg=new SaveFileDialog{Filter="Excel 工作簿 (*.xlsx)|*.xlsx",Title="导出本表 · "+current.Name,
            FileName=name+"-"+DateTime.Today.ToString("yyyyMMdd")+".xlsx"};
        if(dlg.ShowDialog(this)!=true)return;
        if(!dlg.FileName.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))throw new Exception("请使用 .xlsx 扩展名。");
        ExcelBook.Export(book,dlg.FileName,current,visible);
        Alert("已导出「"+current.Name+"」共 "+visible.Count+" 笔。"+(visible.Any(x=>x.Files.Count>0)?"Excel 仅列出附件名，完整保存附件请使用备份账本。":""));
    }
    void Export(){
        var dlg=new SaveFileDialog{Filter="Excel 工作簿 (*.xlsx)|*.xlsx",FileName="收支与车费-"+DateTime.Today.ToString("yyyyMMdd")+".xlsx"};
        if(dlg.ShowDialog(this)==true){if(!dlg.FileName.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))throw new Exception("请使用 .xlsx 扩展名。");ExcelBook.Export(book,dlg.FileName);Alert("已导出 "+sheets.Count+" 张明细表和账户核对表。Excel 仅包含附件名，完整恢复请使用数据库备份。");}
    }
    void AutoBackup(){
        var dir=Directory.CreateDirectory(Path.Combine(Path.GetDirectoryName(book.FileName),"Backups"));
        book.Backup(Path.Combine(dir.FullName,"auto-"+DateTime.Now.ToString("yyyyMMdd-HHmmss-ffff")+".sqlite"));
        foreach(var file in dir.GetFiles("auto-*.sqlite").OrderByDescending(x=>x.Name).Skip(12))try{file.Delete();}catch(IOException){}
    }
    void DropSheet(){if(entries.Count!=0||sheets.Count==1){Alert("仅可删除空表，且需至少保留一张表。");return;}if(Ask("删除空表「"+current.Name+"」？")){AutoBackup();book.Drop(current);Select();}}
    void Edit(){var x=table.SelectedItem as Entry;if(x!=null)Record(x);}
    void Delete(){var x=table.SelectedItem as Entry;if(x!=null&&Ask((x.Link==""?"确认删除这笔记录及所附文件？":"此笔为联动预支，将同时删除两张表中的对应记录。确定删除两笔及所附文件？")+"\n"+string.Join("   ",x.Values(current.Trip)))){AutoBackup();book.Delete(current,x);Refresh();}}
}
