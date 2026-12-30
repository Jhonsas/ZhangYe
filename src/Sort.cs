using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;

public partial class Ledger {
    // Each sheet keeps its own display order for the current session.
    sealed class SortState {
        public string Key;
        public bool Desc;
        public void Toggle(string key){
            Desc=Key==key && !Desc;
            Key=key;
        }
    }
    readonly Dictionary<long,SortState> sheetSorts=new Dictionary<long,SortState>();
    readonly SortState summarySort=new SortState();
    SortState activeSort;
    const string BadgeKey="|badge"; // Field names cannot contain '|'.
    static readonly StringComparer Chinese=StringComparer.Create(CultureInfo.GetCultureInfo("zh-CN"),true);
    static readonly IComparer<IComparable> ValuesComparer=Comparer<IComparable>.Create((a,b)=>
        a==b ? 0 : a is string ? Chinese.Compare((string)a,(string)b) : a.CompareTo(b));

    // Stable sorting keeps the original order for ties. Empty cells always go last.
    static IEnumerable<T> Ordered<T>(IEnumerable<T> rows,Func<T,IComparable> key,bool desc){
        var group=rows.Select(row=>new {Row=row,Value=key(row)}).OrderBy(x=>x.Value==null);
        return (desc ? group.ThenByDescending(x=>x.Value,ValuesComparer)
                     : group.ThenBy(x=>x.Value,ValuesComparer)).Select(x=>x.Row);
    }
    static IComparable Clock(string value){
        DateTime time;
        if(DateTime.TryParseExact(value.Replace('：',':'),new[]{"H:mm","H:mm:ss","H:m"},
            CultureInfo.InvariantCulture,DateTimeStyles.None,out time))
            return "0"+time.ToString("HH:mm:ss",CultureInfo.InvariantCulture);
        return "1"+value;
    }
    List<Entry> SortEntries(List<Entry> rows){
        string key=activeSort.Key;
        if(key==null)return rows;
        int index=Array.IndexOf(current.Order,key);
        return Ordered(rows,r=>{
            string value=key==BadgeKey?r.Badge:r.Fields[index];
            if(string.IsNullOrWhiteSpace(value))return null;
            if(key=="收入")return (IComparable)r.Plus;
            if(key=="支出")return (IComparable)r.Minus;
            if(key=="时间" && current.Trip)return Clock(value);
            // Dates are stored as yyyy-MM-dd. Custom fields are text.
            return value.Trim();
        },activeSort.Desc).ToList();
    }

    static readonly ControlTemplate sortTemplate=(ControlTemplate)XamlReader.Parse(@"
      <ControlTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' TargetType='Button'>
        <Border Name='surface' Background='#EAF0F1' Padding='9,0' BorderThickness='1' BorderBrush='Transparent'>
          <Grid HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}' VerticalAlignment='Center'>
            <Grid.ColumnDefinitions><ColumnDefinition Width='*'/><ColumnDefinition Width='Auto'/></Grid.ColumnDefinitions>
            <TextBlock Text='{TemplateBinding Content}' TextTrimming='CharacterEllipsis' VerticalAlignment='Center'/>
            <StackPanel Grid.Column='1' Margin='6,0,0,0' VerticalAlignment='Center'>
              <Path Name='up' Data='M0,4 L4,0 L8,4 Z' Fill='#82979D'/>
              <Path Name='down' Data='M0,0 L4,4 L8,0 Z' Fill='#82979D' Margin='0,2,0,0'/>
            </StackPanel>
          </Grid>
        </Border>
        <ControlTemplate.Triggers>
          <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='surface' Property='Background' Value='#DDEBEA'/></Trigger>
          <Trigger Property='IsKeyboardFocused' Value='True'><Setter TargetName='surface' Property='BorderBrush' Value='#64AD9F'/></Trigger>
          <Trigger Property='Tag' Value='asc'>
            <Setter TargetName='down' Property='Visibility' Value='Collapsed'/>
            <Setter TargetName='up' Property='Fill' Value='#087768'/>
            <Setter TargetName='surface' Property='Background' Value='#D7F1E8'/>
          </Trigger>
          <Trigger Property='Tag' Value='desc'>
            <Setter TargetName='up' Property='Visibility' Value='Collapsed'/>
            <Setter TargetName='down' Property='Fill' Value='#087768'/>
            <Setter TargetName='surface' Property='Background' Value='#D7F1E8'/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate>");
    sealed class SortHeaders {
        readonly Dictionary<string,Button> buttons=new Dictionary<string,Button>();
        readonly SortState state;
        readonly Action changed;
        public SortHeaders(SortState state,Action changed){this.state=state;this.changed=changed;}
        public Button Add(string key,string label,bool right){
            var button=new Button{Content=label,Template=sortTemplate,FontSize=13,FontWeight=FontWeights.SemiBold,
                Cursor=Cursors.Hand,HorizontalContentAlignment=right?HorizontalAlignment.Right:HorizontalAlignment.Left};
            buttons.Add(key,button);
            button.Click+=(s,e)=>Try(()=>{state.Toggle(key);Update();changed();});
            SetArrow(key,button);
            return button;
        }
        void SetArrow(string key,Button b){
            bool on=key==state.Key;
            b.Tag=on?(state.Desc?"desc":"asc"):"";
            b.Foreground=ColorOf(on?Green:"#45616B");
            b.ToolTip=b.Content+" · 点击"+(on&&!state.Desc?"降序":"升序")+"排列";
            System.Windows.Automation.AutomationProperties.SetName(b,b.Content+(on?(state.Desc?"，降序":"，升序"):"，可排序"));
        }
        public void Update(){foreach(var pair in buttons)SetArrow(pair.Key,pair.Value);}
    }
    SortHeaders detailHeaders;
    void SortDetail(){
        var selected=table.SelectedItem;
        Filter();
        if(selected!=null)table.SelectedItem=selected;
        if(table.Items.Count>0)table.ScrollIntoView(table.Items[0]);
    }
}
