package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Map;

/** Read-only worksheet drawings. Parts are retained, never written or reordered by the viewer. */
public final class SheetDrawings {
    private SheetDrawings() { }
    public static final class Part {
        public final String path;
        public final Map<String,byte[]> packageParts;
        Part(String path,Map<String,byte[]> packageParts) { this.path=path; this.packageParts=packageParts; }
    }
    public static List<Part> read(Map<String,byte[]> parts,String sheet) {
        byte[] rels=parts.get(SheetPictures.relsPath(sheet));
        if(rels==null)return Collections.emptyList();
        List<Part> out=new ArrayList<>();
        try {
            for(String path:SheetPictures.relTargets(rels,SheetPictures.dirOf(sheet),"/drawing").values()) {
                if(out.size()>=SheetPictures.MAX_DRAWINGS)break;
                byte[] xml=parts.get(path);
                if(xml!=null&&xml.length<=4*1024*1024)out.add(new Part(path,parts));
            }
        } catch (Exception ignored) { }
        return out;
    }
}
