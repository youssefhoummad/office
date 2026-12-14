package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RectF;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import javax.xml.parsers.DocumentBuilderFactory;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/** DrawingML preset and custom paths shared by document renderers. File geometry is parsed once, not on draw. */
public final class DrawingGeometry {
    private static Map<String, DrawingGeometry> presets;
    private static final double DEG = Math.PI / (180.0 * 60000.0);
    private final List<String[]> defaults = new ArrayList<>(), guides = new ArrayList<>();
    private final List<Outline> outlines = new ArrayList<>();
    private String[] textRect;
    private static final class Outline {
        double width, height;
        String fill;
        boolean stroke;
        List<String[]> commands = new ArrayList<>();
    }
    public static final class Layer {
        final Path path;
        final String fill;
        final boolean stroke;
        Layer(Path path, String fill, boolean stroke) { this.path=path; this.fill=fill; this.stroke=stroke; }
    }
    private static Element child(Element root, String name) {
        if (root != null) for (Node n=root.getFirstChild();n!=null;n=n.getNextSibling())
            if (n instanceof Element && name.equals(n.getLocalName())) return (Element)n;
        return null;
    }
    private static List<Element> children(Element root) {
        List<Element> list = new ArrayList<>();
        if (root != null) for (Node n=root.getFirstChild();n!=null;n=n.getNextSibling())
            if (n instanceof Element) list.add((Element)n);
        return list;
    }
    public static Map<String,String> adjustments(Element preset) {
        Map<String,String> out = new HashMap<>();
        for (Element e: children(child(preset,"avLst"))) if ("gd".equals(e.getLocalName()) && out.size()<128)
            out.put(e.getAttribute("name"), e.getAttribute("fmla"));
        return out;
    }
    private static List<String[]> formulas(Element list) {
        List<String[]> out=new ArrayList<>();
        for (Element g:children(list)) if (out.size()<1024 && "gd".equals(g.getLocalName())) {
            String formula=g.getAttribute("fmla"),name=g.getAttribute("name");
            if (name.length()<=64&&formula.length()<=128) out.add(new String[]{name,formula});
        }
        return out;
    }
    public static DrawingGeometry custom(Element root) {
        if (root==null) return null;
        DrawingGeometry geometry=new DrawingGeometry();
        geometry.defaults.addAll(formulas(child(root,"avLst")));
        geometry.guides.addAll(formulas(child(root,"gdLst")));
        Element text = child(root,"rect");
        if(text!=null) geometry.textRect=new String[]{text.getAttribute("l"),text.getAttribute("t"),text.getAttribute("r"),text.getAttribute("b")};
        int total=0;
        for (Element xml:children(child(root,"pathLst"))) {
            if (geometry.outlines.size()>=64) break;
            Outline o=new Outline();
            o.width=value(xml.getAttribute("w"),null); o.height=value(xml.getAttribute("h"),null);
            o.fill=xml.getAttribute("fill"); o.stroke=!"0".equals(xml.getAttribute("stroke"))&&!"false".equals(xml.getAttribute("stroke"));
            for (Element e:children(xml)) {
                if (++total>12000) return null;
                String kind=e.getLocalName();
                if ("arcTo".equals(kind)) o.commands.add(new String[]{kind,e.getAttribute("wR"),e.getAttribute("hR"),e.getAttribute("stAng"),e.getAttribute("swAng")});
                else {
                    int count="cubicBezTo".equals(kind)?3:"quadBezTo".equals(kind)?2:"close".equals(kind)?0:1;
                    List<Element> pts=children(e);
                    if (pts.size()!=count) continue;
                    String[] cmd=new String[1+2*count]; cmd[0]=kind;
                    for (int i=0;i<count;i++) { cmd[1+i*2]=pts.get(i).getAttribute("x"); cmd[2+i*2]=pts.get(i).getAttribute("y"); }
                    o.commands.add(cmd);
                }
            }
            geometry.outlines.add(o);
        }
        return geometry.outlines.isEmpty()?null:geometry;
    }
    public static synchronized DrawingGeometry preset(Context context,String name) {
        if (name==null) return null;
        if (presets==null) {
            presets=new HashMap<>();
            try (InputStream input=context.getResources().openRawResource(R.raw.drawingml_presets)) {
                DocumentBuilderFactory factory=DocumentBuilderFactory.newInstance(); factory.setNamespaceAware(true);
                factory.setExpandEntityReferences(false);
                Element all=factory.newDocumentBuilder().parse(input).getDocumentElement();
                for (Element e:children(all)) {
                    DrawingGeometry g=custom(e);
                    if (g!=null) presets.put(e.getLocalName(),g);
                }
            } catch (Exception e) { android.util.Log.e("DrawingGeometry","Unable to load built-in DrawingML presets",e); }
        }
        return presets.get(name);
    }
    private static double value(String token,Map<String,Double> values) {
        if (values!=null) { Double v=values.get(token); if (v!=null)return v; }
        try { double v=Double.parseDouble(token); return Double.isFinite(v)?v:0; }
        catch (NumberFormatException e) { return 0; }
    }
    private static double formula(String f,Map<String,Double> values) {
        String[] t=f.trim().split("\\s+"); double a=t.length>1?value(t[1],values):0,b=t.length>2?value(t[2],values):0,c=t.length>3?value(t[3],values):0;
        double r;
        switch(t[0]) {
            case "*/": r=a*b/c;break;
            case "+-": r=a+b-c;break;
            case "+/": r=(a+b)/c;break;
            case "?:": r=a>0?b:c;break;
            case "abs": r=Math.abs(a);break;
            case "at2": r=Math.atan2(b,a)/DEG;break;
            case "cat2": r=a*Math.cos(Math.atan2(c,b));break;
            case "sat2": r=a*Math.sin(Math.atan2(c,b));break;
            case "cos": r=a*Math.cos(b*DEG);break;
            case "sin": r=a*Math.sin(b*DEG);break;
            case "tan": r=a*Math.tan(b*DEG);break;
            case "max": r=Math.max(a,b);break;
            case "min": r=Math.min(a,b);break;
            case "mod": r=Math.hypot(a,Math.hypot(b,c));break;
            case "pin": r=Math.max(a,Math.min(b,c));break;
            case "sqrt": r=Math.sqrt(a);break;
            default:r=a;
        }
        return Double.isFinite(r)?r:0;
    }
    private Map<String,Double> evaluate(double w,double h,Map<String,String> adjustments) {
        Map<String,Double> v=new HashMap<>();
        v.put("w",w);v.put("h",h);v.put("l",0d);v.put("t",0d);v.put("r",w);v.put("b",h);v.put("hc",w/2);v.put("vc",h/2);
        double ss=Math.min(w,h); v.put("ss",ss); v.put("ls",Math.max(w,h));
        for (int i:new int[]{2,3,4,5,6,8,10,12,16,20,24,32}) {v.put("wd"+i,w/i);v.put("hd"+i,h/i);v.put("ssd"+i,ss/i);}
        for (int i:new int[]{2,4,8}) for(int n=1;n<i;n+=2) v.put((n==1?"":""+n)+"cd"+i,21600000.0*n/i);
        for(String[] f:defaults) v.put(f[0],formula(adjustments!=null&&adjustments.containsKey(f[0])?adjustments.get(f[0]):f[1],v));
        for(String[] f:guides) v.put(f[0],formula(f[1],v));
        return v;
    }
    public RectF textBounds(RectF bounds,Map<String,String> adjustment) {
        if(textRect==null) return bounds;
        Map<String,Double> v=evaluate(bounds.width(),bounds.height(),adjustment);
        float l=(float)value(textRect[0],v), t=(float)value(textRect[1],v), r=(float)value(textRect[2],v), b=(float)value(textRect[3],v);
        if(r<=l||b<=t)return bounds;
        return new RectF(bounds.left+l,bounds.top+t,bounds.left+r,bounds.top+b);
    }

    public List<Layer> paths(RectF b,Map<String,String> adjustments) {
        double w=Math.max(.01,b.width()),h=Math.max(.01,b.height()); Map<String,Double> v=evaluate(w,h,adjustments);
        List<Layer> out=new ArrayList<>();
        for(Outline o:outlines) {
            double sx=o.width>0?w/o.width:1,sy=o.height>0?h/o.height:1;
            Path p=new Path(); double x=0,y=0,mx=0,my=0;
            for(String[] c:o.commands) {
                if ("close".equals(c[0])) {p.close();x=mx;y=my;continue;}
                double a=value(c[1],v),d=value(c[2],v);
                switch(c[0]) {
                    case "moveTo": x=mx=a;y=my=d;p.moveTo(px(x,sx,b.left),px(y,sy,b.top));break;
                    case "lnTo": x=a;y=d;p.lineTo(px(x,sx,b.left),px(y,sy,b.top));break;
                    case "quadBezTo": x=value(c[3],v);y=value(c[4],v);p.quadTo(px(a,sx,b.left),px(d,sy,b.top),px(x,sx,b.left),px(y,sy,b.top));break;
                    case "cubicBezTo": x=value(c[5],v);y=value(c[6],v);p.cubicTo(px(a,sx,b.left),px(d,sy,b.top),px(value(c[3],v),sx,b.left),px(value(c[4],v),sy,b.top),px(x,sx,b.left),px(y,sy,b.top));break;
                    case "arcTo": {
                        double rx=Math.abs(a),ry=Math.abs(d); if(rx==0||ry==0)break;
                        double angle=value(c[3],v)*DEG,sweep=value(c[4],v)*DEG;
                        double start=parameter(rx,ry,angle), end=parameter(rx,ry,angle+sweep);
                        double delta=end-start;
                        if (Math.abs(sweep)>=Math.PI*2-1e-7) delta=Math.copySign(Math.PI*2,sweep);
                        else if(sweep>0&&delta<0)delta+=Math.PI*2; else if(sweep<0&&delta>0)delta-=Math.PI*2;
                        double cx=x-rx*Math.cos(start),cy=y-ry*Math.sin(start);
                        RectF oval=new RectF(px(cx-rx,sx,b.left),px(cy-ry,sy,b.top),px(cx+rx,sx,b.left),px(cy+ry,sy,b.top));
                        if (Math.abs(delta)>=Math.PI*2-1e-7) {
                            p.arcTo(oval,(float)Math.toDegrees(start),(float)Math.copySign(180,delta),false);
                            p.arcTo(oval,(float)(Math.toDegrees(start)+Math.copySign(180,delta)),(float)Math.copySign(180,delta),false);
                        } else p.arcTo(oval,(float)Math.toDegrees(start),(float)Math.toDegrees(delta),false);
                        x=cx+rx*Math.cos(start+delta);y=cy+ry*Math.sin(start+delta);break;
                    }
                }
            }
            out.add(new Layer(p,o.fill,o.stroke));
        }
        return out;
    }
    private static float px(double v,double s,float offset) { return (float)(Math.max(-1e6,Math.min(1e6,v*s))+offset); }
    private static double parameter(double rx,double ry,double angle) { return Math.atan2(rx*Math.sin(angle),ry*Math.cos(angle)); }
    public static Path silhouette(List<Layer> paths) {
        Path result=new Path(); for(Layer l:paths) if(!"none".equals(l.fill)) result.op(l.path,Path.Op.UNION);
        if (result.isEmpty()) for(Layer l:paths) result.addPath(l.path);
        return result;
    }
    public static void draw(Canvas canvas,List<Layer> paths,Paint fill,Paint line) {
        int base=fill==null?0:fill.getColor();
        // DrawingML's stroke-only paths are details over the fills. Some presets (chart star/plus/X)
        // list the detail before the enclosing fill, so painting in XML order would cover every detail.
        for(Layer l:paths) if (fill!=null&&!"none".equals(l.fill)) {
            fill.setColor(shade(base,l.fill));
            canvas.drawPath(l.path,fill);
            if (line!=null&&l.stroke) canvas.drawPath(l.path,line);
        }
        if(line!=null) for(Layer l:paths) if(l.stroke&&(fill==null||"none".equals(l.fill))) canvas.drawPath(l.path,line);
        if(fill!=null)fill.setColor(base);
    }
    private static int shade(int color,String mode) {
        float mix="darken".equals(mode)?-.4f:"darkenLess".equals(mode)?-.2f:"lighten".equals(mode)?.4f:"lightenLess".equals(mode)?.2f:0;
        int edge=mix<0?0:255; float f=Math.abs(mix);
        return Color.argb(Color.alpha(color),Math.round(Color.red(color)*(1-f)+edge*f),Math.round(Color.green(color)*(1-f)+edge*f),Math.round(Color.blue(color)*(1-f)+edge*f));
    }
}
