using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Collections.Generic;

// Read-only HWP 5 compound-file text extraction; never executes document controls.
public static class WorshipHwpReader {
    sealed class Entry { public string Name; public uint Start; public long Size; }
    sealed class Compound {
        byte[] data, mini; int sector, miniSector; uint[] fat, miniFat;
        public List<Entry> Entries = new List<Entry>();
        static uint U(byte[] a,int p) { return BitConverter.ToUInt32(a,p); }
        byte[] Sector(uint n) { long p=((long)n+1)*sector; if(p<0||p+sector>data.Length)throw new InvalidDataException("HWP sector out of bounds"); byte[] b=new byte[sector]; Buffer.BlockCopy(data,(int)p,b,0,sector); return b; }
        byte[] Chain(uint start,uint[] table,bool small,long size) {
            using(var m=new MemoryStream()) {
                var seen=new HashSet<uint>(); uint n=start;
                while(n<0xFFFFFFFA) {
                    if(n>=table.Length||!seen.Add(n))throw new InvalidDataException("Invalid HWP stream chain");
                    if(small) { long p=(long)n*miniSector; if(p+miniSector>mini.Length)throw new InvalidDataException("Invalid HWP mini stream"); m.Write(mini,(int)p,miniSector); }
                    else { byte[] b=Sector(n);m.Write(b,0,b.Length); }
                    if(m.Length>128*1024*1024)throw new InvalidDataException("HWP stream too large");
                    n=table[n];
                }
                byte[] result=m.ToArray(); if(size>=0) { if(size>result.Length)throw new InvalidDataException("Truncated HWP stream");Array.Resize(ref result,(int)size); } return result;
            }
        }
        static uint[] Words(byte[] b) { uint[] a=new uint[b.Length/4];for(int i=0;i<a.Length;i++)a[i]=U(b,i*4);return a; }
        public Compound(string path) {
            using(var file=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))using(var memory=new MemoryStream()){file.CopyTo(memory);data=memory.ToArray();}
            if(data.Length<512||BitConverter.ToUInt64(data,0)!=0xE11AB1A1E011CFD0UL)throw new InvalidDataException("HWP 5 파일이 아닙니다. HWPX는 아직 지원하지 않습니다.");
            sector=1<<BitConverter.ToUInt16(data,30);miniSector=1<<BitConverter.ToUInt16(data,32);
            if((sector!=512&&sector!=4096)||miniSector!=64)throw new InvalidDataException("Unsupported compound format");
            var ids=new List<uint>(); for(int i=0;i<109;i++){uint n=U(data,76+i*4);if(n<0xFFFFFFFA)ids.Add(n);}
            uint next=U(data,68);uint count=U(data,72);
            if(count>data.Length/sector)throw new InvalidDataException("Invalid DIFAT");
            for(uint i=0;i<count&&next<0xFFFFFFFA;i++){byte[] d=Sector(next);for(int k=0;k<sector/4-1;k++){uint n=U(d,k*4);if(n<0xFFFFFFFA)ids.Add(n);}next=U(d,sector-4);}
            using(var m=new MemoryStream()){foreach(uint id in ids){byte[] b=Sector(id);m.Write(b,0,b.Length);}fat=Words(m.ToArray());}
            byte[] dir=Chain(U(data,48),fat,false,-1);Entry root=null;
            for(int p=0;p+128<=dir.Length;p+=128){int len=BitConverter.ToUInt16(dir,p+64);byte type=dir[p+66];if(len<2||len>64||type==0)continue;var e=new Entry{Name=Encoding.Unicode.GetString(dir,p,len-2),Start=U(dir,p+116),Size=BitConverter.ToInt64(dir,p+120)};if(e.Size<0||e.Size>128*1024*1024)throw new InvalidDataException("HWP entry too large");if(type==5)root=e;else if(type==2)Entries.Add(e);}
            if(root==null)throw new InvalidDataException("Missing HWP root");mini=Chain(root.Start,fat,false,root.Size);
            miniFat=Words(Chain(U(data,60),fat,false,-1));
        }
        public byte[] Read(Entry e) { return Chain(e.Start,e.Size<4096?miniFat:fat,e.Size<4096,e.Size); }
    }
    public static string[] ReadParagraphs(string path) {
        var c=new Compound(path);var header=c.Entries.Find(e=>e.Name=="FileHeader");if(header==null)throw new InvalidDataException("한글 문서 헤더를 찾지 못했습니다.");byte[] h=c.Read(header);
        if(h.Length<40||!Encoding.ASCII.GetString(h,0,17).StartsWith("HWP Document File"))throw new InvalidDataException("지원하지 않는 한글 문서입니다.");
        uint flags=BitConverter.ToUInt32(h,36);if((flags&6)!=0)throw new InvalidDataException("암호 또는 배포용 보호 문서는 지원하지 않습니다. 일반 HWP로 저장하세요.");
        bool compressed=(flags&1)!=0;var output=new List<string>();var sections=c.Entries.FindAll(e=>e.Name.StartsWith("Section"));sections.Sort((a,b)=>int.Parse(a.Name.Substring(7)).CompareTo(int.Parse(b.Name.Substring(7))));
        foreach(var section in sections){byte[] b=c.Read(section);if(compressed){using(var input=new MemoryStream(b))using(var z=new DeflateStream(input,CompressionMode.Decompress))using(var m=new MemoryStream()){byte[] buf=new byte[8192];int n;while((n=z.Read(buf,0,buf.Length))>0){m.Write(buf,0,n);if(m.Length>64*1024*1024)throw new InvalidDataException("HWP section too large");}b=m.ToArray();}}
            int p=0;while(p+4<=b.Length){uint rec=BitConverter.ToUInt32(b,p);p+=4;int tag=(int)(rec&1023),len=(int)(rec>>20);if(len==4095){if(p+4>b.Length)throw new InvalidDataException("Invalid record");len=BitConverter.ToInt32(b,p);p+=4;}if(len<0||len>b.Length-p)throw new InvalidDataException("Invalid HWP record length");
                if(tag==67){var s=new StringBuilder();for(int q=p;q+1<p+len;q+=2){int ch=BitConverter.ToUInt16(b,q);if(ch>=32)s.Append((char)ch);else if(ch==10||ch==13)s.Append(' ');else if(ch==0||ch==24||ch==30||ch==31){}else{if(ch==9)s.Append(' ');q+=14;}}string text=s.ToString().Trim();if(text.Length>0)output.Add(text);}
                p+=len;
            }
        }
        return output.ToArray();
    }
}
