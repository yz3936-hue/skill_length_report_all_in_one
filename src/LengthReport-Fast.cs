// C# 5 compatible helpers for Windows PowerShell 5.1. No external dependencies.
using System;
using System.Xml;
using System.Text;
using System.Text.RegularExpressions;
using System.Globalization;
using System.Collections;
using System.Collections.Generic;
public sealed class LRColor {
 public string Fill,Font; public int Indent,PrefixLength;
 public string Key(int b) { return b+"/"+Fill+"/"+Font+"/"+Indent; }
}
public sealed class LRData {
 public List<object> Rows=new List<object>();
 public List<object> CellColors=new List<object>();
 public Dictionary<string,LRColor> Colors=new Dictionary<string,LRColor>();
}
public static class LRFast {
 static LRColor AsColor(object value) {
  System.Management.Automation.PSObject wrapper=value as System.Management.Automation.PSObject;
  return (LRColor)(wrapper==null?value:wrapper.BaseObject);
 }
 static CultureInfo inv=CultureInfo.InvariantCulture;
 static Regex space=new Regex(@"\s+",RegexOptions.Compiled);
 static Regex number=new Regex(@"^[+-]?\d+(?:\.\d+)?$",RegexOptions.Compiled);
 static Regex hyphens=new Regex("-{5}",RegexOptions.Compiled);
 public static string Clean(string s) { return space.Replace(s," ").Trim(); }
 static string Color(string s,string fallback) {
  s=s.Trim().ToLowerInvariant(); if(s==""||s=="transparent")return fallback;
  string[] names={"white","black","red","green","blue","yellow","gray","grey","cyan","magenta"};
  string[] rgb={"FFFFFF","000000","FF0000","008000","0000FF","FFFF00","808080","808080","00FFFF","FF00FF"};
  int n=Array.IndexOf(names,s); if(n>=0)return "FF"+rgb[n];
  if(Regex.IsMatch(s,@"^#[a-f0-9]{6}$"))return "FF"+s.Substring(1).ToUpperInvariant();
  if(Regex.IsMatch(s,@"^#[a-f0-9]{3}$"))return ("FF"+s[1]+s[1]+s[2]+s[2]+s[3]+s[3]).ToUpperInvariant();
  throw new Exception("Unsupported HTML color: "+s);
 }
 public static LRData Parse(XmlNodeList trs,int width,string stripe) {
  LRData d=new LRData();
  for(int r=4;r<trs.Count;r++) {
   XmlElement tr=(XmlElement)trs[r]; if(tr.ChildNodes.Count!=width)throw new Exception("Column count mismatch at source row "+(r+1));
   string fill=Color(tr.GetAttribute("bgcolor"),(r+1)%2==0?stripe:"FFFFFFFF");
   object[] row=new object[width],colors=new object[width];
   for(int c=0;c<width;c++) {
    XmlElement cell=(XmlElement)tr.ChildNodes[c]; int indent=0;
    foreach(XmlNode child in cell.ChildNodes) {
     XmlElement e=child as XmlElement;
     if(e!=null&&Regex.IsMatch(e.GetAttribute("class"),@"(^|\s)hiddenPrefix(\s|$)"))indent+=hyphens.Matches(e.InnerText).Count;
    }
    if(indent>250)throw new Exception("Unsupported CM hierarchy depth.");
    string css=cell.GetAttribute("style"),bg=cell.GetAttribute("bgcolor"),key=fill+"|"+bg+"|"+css+"|"+indent;
    LRColor col;
    if(!d.Colors.TryGetValue(key,out col)) {
     col=new LRColor();col.Fill=Color(bg,fill);col.Font="FF172B3A";col.Indent=indent;
     foreach(string rule in css.Split(';')) { int sep=rule.IndexOf(':');if(sep<0)continue;
      string name=rule.Substring(0,sep).Trim().ToLowerInvariant(),v=rule.Substring(sep+1);
      if(name=="color")col.Font=Color(v,col.Font);if(name=="background-color")col.Fill=Color(v,col.Fill);
     } d.Colors.Add(key,col);
    } colors[c]=col;
    XmlNode visible=cell;
    if(cell.FirstChild is XmlElement) {
     visible=cell.CloneNode(true);
     foreach(XmlNode child in visible.SelectNodes(".//*[contains(concat(' ',normalize-space(@class),' '),' hiddenPrefix ')]")) child.ParentNode.RemoveChild(child);
    }
    // Preserve the Dsn board name's internal spaces for exact identity checks.
    // Do not normalize other cells differently from previous releases.
    string value=(r==4 && c==2) ? visible.InnerText.Replace('\u00a0',' ').Trim() : Clean(visible.InnerText);
    row[c]=value.Length==0?null:(c>=4&&number.IsMatch(value)?(object)double.Parse(value,inv):value);
   }d.Rows.Add(row);d.CellColors.Add(colors);
  }return d;
 }
 public static double[] Widths(IList rows,string[] headers,int width) {
  double[] w=new double[width];
  for(int c=0;c<width;c++) {
   w[c]=Math.Max(19,Math.Min(28,Math.Ceiling(headers[c].Length/3.0)+2));
   foreach(object obj in rows) { string s=((object[])obj)[c] as string;if(s!=null)w[c]=Math.Max(w[c],Math.Min(65,s.Length+2)); }
  }w[0]=12;w[1]=8;w[2]=62;w[3]=25;return w;
 }
 static string Column(int c) { string s="";for(c++;c>0;c=(c-1)/26)s=(char)(65+(c-1)%26)+s;return s; }
 public static int AppendRows(StringBuilder xml,IList rows,IList colors,int width,double[] widths,IDictionary styles,Dictionary<string,int> map,List<string> strings,List<int> prefixes) {
  int refs=0;string[] cols=new string[width];for(int c=0;c<width;c++)cols[c]=Column(c);
  for(int r=0;r<rows.Count;r++) {
   object[] row=(object[])rows[r],rowColors=(object[])colors[r];double height=20;
   for(int c=0;c<width;c++){string v=row[c] as string;if(v!=null)height=Math.Max(height,15*Math.Ceiling((v.Length+2)/Math.Max(1,widths[c]-2)));}
   xml.Append("<row r=\"").Append(r+6).Append("\" ht=\"").Append(height.ToString(inv)).Append("\" customHeight=\"1\">");
   for(int c=0;c<width;c++) {
    object v=row[c];LRColor co=AsColor(rowColors[c]);string key=co.Key(v is double?2:0);
    if(!styles.Contains(key))throw new Exception("Missing cell style: "+key);
    xml.Append("<c r=\"").Append(cols[c]).Append(r+6).Append("\" s=\"").Append(styles[key]).Append('"');
    if(v==null){xml.Append("/>");continue;}
    if(v is double){double n=(double)v;if(double.IsNaN(n)||double.IsInfinity(n))throw new Exception("Non-finite number");xml.Append("><v>").Append(n.ToString("R",inv)).Append("</v></c>");}
    else {
     string value=(string)v;XmlConvert.VerifyXmlChars(value);string sk="0:"+value;int index;
     if(!map.TryGetValue(sk,out index)){index=strings.Count;map.Add(sk,index);strings.Add(value);prefixes.Add(0);}
     refs++;xml.Append(" t=\"s\"><v>").Append(index).Append("</v></c>");
    }
   }xml.Append("</row>");
  }return refs;
 }
 public static void VerifyRows(IDictionary cells,IList rows,IList colors,IList testColors,IList shared,int width,string sheet) {
  for(int r=0;r<rows.Count;r++)for(int c=0;c<width;c++) {
   string addr=Column(c)+(r+6);XmlElement cell=cells[addr] as XmlElement;string loc=sheet+"!"+addr;
   if(cell==null)throw new Exception("Missing cell: "+loc);
   if(cell["f"]!=null)throw new Exception("Unexpected formula: "+loc);
   object expected=((object[])rows[r])[c];XmlElement v=cell["v"];
   if(expected==null){if(v!=null||cell.HasAttribute("t"))throw new Exception("Blank changed: "+loc);}
   else if(expected is double){if(v==null||cell.HasAttribute("t")||double.Parse(v.InnerText,inv)!=(double)expected)throw new Exception("Numeric changed: "+loc);}
   else { int n;if(v==null||cell.GetAttribute("t")!="s"||!int.TryParse(v.InnerText,out n)||n<0||n>=shared.Count||!String.Equals((string)shared[n],(string)expected,StringComparison.Ordinal))throw new Exception("Text changed: "+loc); }
   int style=int.Parse(cell.GetAttribute("s"),inv);if(style<0||style>=testColors.Count)throw new Exception("Invalid style: "+loc);
   System.Management.Automation.PSObject actual=System.Management.Automation.PSObject.AsPSObject(testColors[style]);
   LRColor want=AsColor(((object[])colors[r])[c]);
   if((string)actual.Properties["Fill"].Value!=want.Fill||(string)actual.Properties["Font"].Value!=want.Font||Convert.ToInt32(actual.Properties["Indent"].Value)!=want.Indent)throw new Exception("Color/indent changed: "+loc);
  }
 }
}
