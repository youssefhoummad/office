package com.hyv.excelviewer;

import android.graphics.*;

/** DrawingML stroke styling and endpoint marks, independent of document format. */
public final class DrawingStroke {
    private DrawingStroke() { }
    public static void apply(Paint p, String dash,String cap,String join,float width) {
        p.setStrokeWidth(width);
        p.setStrokeCap("rnd".equals(cap)||"sysDot".equals(dash)?Paint.Cap.ROUND:"sq".equals(cap)?Paint.Cap.SQUARE:Paint.Cap.BUTT);
        p.setStrokeJoin("miter".equals(join)?Paint.Join.MITER:"bevel".equals(join)?Paint.Join.BEVEL:Paint.Join.ROUND);
        p.setStrokeMiter(8);
        float[] lengths;
        switch (dash==null?"":dash) {
            case "dash": lengths=new float[]{4,3};break;
            case "dot": lengths=new float[]{1,3};break;
            case "sysDot": lengths=new float[]{.01f,2};break;
            case "sysDash": lengths=new float[]{2,1};break;
            case "dashDot": lengths=new float[]{4,3,1,3};break;
            case "lgDash": lengths=new float[]{8,3};break;
            case "lgDashDot": lengths=new float[]{8,3,1,3};break;
            case "lgDashDotDot": lengths=new float[]{8,3,1,3,1,3};break;
            case "sysDashDot": lengths=new float[]{3,1,1,1};break;
            case "sysDashDotDot": lengths=new float[]{3,1,1,1,1,1};break;
            default: lengths=null;
        }
        if (lengths==null) p.setPathEffect(null); else {
            for(int i=0;i<lengths.length;i++) lengths[i]*=width;
            p.setPathEffect(new DashPathEffect(lengths,0));
        }
    }
    public static void markers(Canvas canvas,Path p,Paint stroke,String head,String tail) {
        if ((head==null||"none".equals(head)) && (tail==null||"none".equals(tail))) return;
        PathMeasure measure=new PathMeasure(p,false);
        float[] pos=new float[2],tan=new float[2];
        if (head!=null && measure.getPosTan(0,pos,tan)) marker(canvas,pos[0],pos[1],-tan[0],-tan[1],stroke,head);
        if (tail!=null && measure.getPosTan(measure.getLength(),pos,tan)) marker(canvas,pos[0],pos[1],tan[0],tan[1],stroke,tail);
    }
    private static void marker(Canvas c,float x,float y,float dx,float dy,Paint stroke,String kind) {
        if ("none".equals(kind)||kind.isEmpty()) return;
        float size=Math.max(2,stroke.getStrokeWidth()*3);
        int save=c.save(); c.translate(x,y); c.rotate((float)Math.toDegrees(Math.atan2(dy,dx)));
        Paint p=new Paint(stroke); p.setPathEffect(null); p.setStyle(Paint.Style.FILL);
        Path m=new Path();
        switch(kind) {
            case "oval": c.drawOval(-size,-size/2,0,size/2,p);break;
            case "diamond": m.moveTo(0,0);m.lineTo(-size/2,-size/2);m.lineTo(-size,0);m.lineTo(-size/2,size/2);m.close();c.drawPath(m,p);break;
            case "arrow": p.setStyle(Paint.Style.STROKE);m.moveTo(-size,-size/2);m.lineTo(0,0);m.lineTo(-size,size/2);c.drawPath(m,p);break;
            default: m.moveTo(0,0);m.lineTo(-size,-size/2);if("stealth".equals(kind))m.lineTo(-size*.72f,0);m.lineTo(-size,size/2);m.close();c.drawPath(m,p);
        }
        c.restoreToCount(save);
    }
}
