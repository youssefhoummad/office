package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

/**
 * The tools panel of a presentation: its tabs in the order the member asked for, and inside each tab the items it carries.
 * The shape of the panel is his: a strip of tabs, four tiles at the top of a tab, then rows with a chevron and an icon.
 *
 * <p>Design only for now: every item is present and tappable, and an item whose function is not built yet says so in one
 * quiet line instead of doing nothing. Pure data, so the host tests can check the tabs, the order and the wording without
 * a screen.
 */
public final class SlideRibbon {

    private SlideRibbon() {}

    /** What an item is drawn as: a tile, a row that opens something (chevron), a row that acts, or a switch row. */
    public enum Kind { TILE, ROW, ACTION, SWITCH, HEADING, GRID }

    /** What an item does when it is tapped: nothing but a quiet line, or one of the app's own view options. */
    public enum Do { NONE, ROTATE, NEW_SLIDE, PLAY_HERE, PLAY_START }

    /** One item of a tab: what it says, how it is drawn, its icon, and the line it says when tapped. */
    public static final class Item {
        public final String label;
        public final Kind kind;
        public final int icon;
        public final String note;
        public final Do doit;
        /** A grey value shown beside the label, as his picture has it, or null. */
        public final String sub;
        /** Rows that share a group sit in one card, the way his pictures separate them. */
        public final int group;
        /** True for the one item his picture draws as chosen, so it is drawn inside a highlighted box. */
        public boolean selected;
        /** Drawn greyed and not tappable: the function is not there, so the row must not look ready. */
        public boolean off;

        Item(String label, Kind kind, int icon, String note, Do doit, String sub, int group) {
            this.label = label;
            this.kind = kind;
            this.icon = icon;
            this.note = note;
            this.doit = doit;
            this.sub = sub;
            this.group = group;
        }
    }

    /** The tabs, in his order, starting with the one he has been looking at. */
    public static final String[] TABS = {"إدراج", "تشغيل", "عرض", "التصميم", "الانتقالات"};

    /** The line every unbuilt item says. Quiet, and the same everywhere, so it never reads as a fault. */
    public static final String NOT_BUILT = "هذه الميزة لم تُبنَ بعد";

    private static Item tile(String label, int icon) {
        return new Item(label, Kind.TILE, icon, NOT_BUILT, Do.NONE, null, 0);
    }

    /** A tile that opens a page of its own, as his شريحة جديدة opens the layout page. */
    private static Item tileThatOpens(String label, int icon, Do doit) {
        return new Item(label, Kind.TILE, icon, NOT_BUILT, doit, null, 0);
    }

    private static Item row(String label, int icon) {
        return new Item(label, Kind.ROW, icon, NOT_BUILT, Do.NONE, null, 1);
    }

    private static Item switcher(String label, int icon) {
        return new Item(label, Kind.SWITCH, icon, NOT_BUILT, Do.NONE, null, 1);
    }

    /** A row that does its work on the spot, so it carries no chevron, as his picture has it. */
    private static Item action(int group, String label, int icon) {
        return new Item(label, Kind.ACTION, icon, NOT_BUILT, Do.NONE, null, group);
    }

    /** A group heading above a grid, as خفيف and مثير stand in his picture. */
    private static Item heading(String label) {
        return new Item(label, Kind.HEADING, 0, null, Do.NONE, null, 0);
    }

    /** One cell of a transition grid: its own small preview over its name, five across. */
    private static Item grid(String label, int icon) {
        return new Item(label, Kind.GRID, icon, NOT_BUILT, Do.NONE, null, 0);
    }

    /** A row with a grey value beside its label. */
    private static Item rowWith(int group, String label, String sub, int icon) {
        return new Item(label, Kind.ROW, icon, NOT_BUILT, Do.NONE, sub, group);
    }

    /** A play row that starts the show: it acts on the spot, so it carries no chevron. */
    private static Item playing(String label, int icon, Do doit) {
        return new Item(label, Kind.ACTION, icon, null, doit, null, 1);
    }

    /** A row whose function is still missing: greyed, and it says so if it is tapped. */
    private static Item notYet(String label, int icon) {
        Item item = new Item(label, Kind.ACTION, icon, NOT_BUILT, Do.NONE, null, 1);
        item.off = true;
        return item;
    }

    /** The items of one tab, in his order: the tiles first, then the rows. */
    public static List<Item> items(int tab) {
        switch (tab) {
            case 0:
                return new ArrayList<>(Arrays.asList(
                        tile("تعليق", R.drawable.tb_note_plus),
                        tile("صورة", R.drawable.tb_photo),
                        tile("مربع نص", R.drawable.tb_text_box),
                        tileThatOpens("شريحة جديدة", R.drawable.tb_square_plus, Do.NEW_SLIDE),
                        row("شكل", R.drawable.tb_circle_square),
                        row("تخطيط", R.drawable.tb_layout_a),
                        row("مخطط", R.drawable.tb_chart_bar),
                        row("الجدول", R.drawable.tb_table_grid),
                        row("رسومات ذكية", R.drawable.tb_smartart),
                        row("فيديو", R.drawable.tb_video),
                        row("صوت", R.drawable.tb_sound),
                        row("موسيقى الخلفية", R.drawable.tb_music),
                        row("ارتباط تشعبي", R.drawable.tb_link)));
            case 1:
                return new ArrayList<>(Arrays.asList(
                        playing("من الشريحة الحالية", R.drawable.tb_play, Do.PLAY_HERE),
                        playing("من البداية", R.drawable.tb_play_start, Do.PLAY_START),
                        notYet("تشغيل تلقائي", R.drawable.tb_auto_play)));
            case 2:
                // His عرض tab: the app's own view options, in his order. The two switches stay switches, as he drew them.
                return new ArrayList<>(Arrays.asList(
                        row("بحث", R.drawable.tb_search),
                        new Item("تدوير الشاشة", Kind.ROW, R.drawable.tb_rotate, NOT_BUILT, Do.ROTATE, null, 1),
                        switcher("تقليب الصفحات بأزرار مستوى الصوت", R.drawable.tb_page_turn),
                        switcher("إظهار كافة التعليقات", R.drawable.tb_eye),
                        row("صور مصغرة", R.drawable.tb_slide_thumbs)));
            case 3:
                // His التصميم tab: two tiles across, then two cards. The first card's rows act on the spot, so they
                // carry no chevron; the second card's two rows open something, so they do.
                return new ArrayList<>(Arrays.asList(
                        tile("لون الخلفية", R.drawable.tb_circle_filled),
                        tile("صورة الخلفية", R.drawable.tb_photo),
                        action(1, "إزالة الخلفية لهذه الشريحة", R.drawable.tb_image_off),
                        action(1, "تطبيق على جميع الشرائح", R.drawable.tb_image_apply),
                        rowWith(2, "التخطيط", null, R.drawable.tb_layout_rect),
                        rowWith(2, "حجم الشريحة", "(16:9) شاشة عريضة", R.drawable.tb_slide_size)));
            case 4: {
                // His الانتقالات tab: one row that applies to every slide, then three groups of previews, five
                // across, in his order and his wording. بلا is drawn as the chosen one, as his picture has it.
                List<Item> out = new ArrayList<>();
                out.add(new Item("تطبيق الخلفية على كافة الشرائح", Kind.ACTION, R.drawable.tb_tr_apply,
                        NOT_BUILT, Do.NONE, null, 1));
                out.add(heading("خفيف"));
                out.add(chosen(grid("بلا", R.drawable.tb_tr_none)));
                out.add(grid("إخفاء وظهور", R.drawable.tb_tr_hide_show));
                out.add(grid("تلاشي", R.drawable.tb_tr_fade));
                out.add(grid("دفع", R.drawable.tb_tr_push));
                out.add(grid("مسح", R.drawable.tb_tr_wipe));
                out.add(grid("فصل", R.drawable.tb_tr_split));
                out.add(grid("كشف", R.drawable.tb_tr_reveal));
                out.add(grid("أشرطة عشوائية", R.drawable.tb_tr_bars));
                out.add(grid("شكل", R.drawable.tb_tr_shape));
                out.add(grid("إظهار", R.drawable.tb_tr_uncover));
                out.add(grid("صفحة غلاف", R.drawable.tb_tr_cover_page));
                out.add(grid("وميض", R.drawable.tb_tr_flash));
                out.add(heading("مثير"));
                out.add(grid("ربتة عنق", R.drawable.tb_tr_knot));
                out.add(grid("حظر", R.drawable.tb_tr_block));
                out.add(grid("أرجوحة", R.drawable.tb_tr_swing));
                out.add(grid("ظهور", R.drawable.tb_tr_appear));
                out.add(grid("انفجار", R.drawable.tb_tr_explode));
                out.add(grid("بريق", R.drawable.tb_tr_glitter));
                out.add(grid("شظايا", R.drawable.tb_tr_shards));
                out.add(grid("سقوط", R.drawable.tb_tr_fall));
                out.add(grid("انحدار", R.drawable.tb_tr_slope));
                out.add(grid("طائرة", R.drawable.tb_tr_plane));
                out.add(grid("تبديد", R.drawable.tb_tr_dissolve));
                out.add(grid("لوحة شطرنج", R.drawable.tb_tr_chess));
                out.add(grid("ستائر", R.drawable.tb_tr_curtain));
                out.add(grid("ساعة", R.drawable.tb_tr_clock));
                out.add(grid("الانتقالات", R.drawable.tb_tr_morph));
                out.add(grid("انعكاس", R.drawable.tb_tr_flip));
                out.add(grid("معرض", R.drawable.tb_tr_gallery));
                out.add(grid("مكعب", R.drawable.tb_tr_cube));
                out.add(grid("أبواب", R.drawable.tb_tr_doors));
                out.add(grid("مربع", R.drawable.tb_tr_square));
                out.add(grid("تمشيط", R.drawable.tb_tr_comb));
                out.add(grid("تكبير/تصغير", R.drawable.tb_tr_zoom));
                out.add(grid("عشوائي", R.drawable.tb_tr_random));
                out.add(heading("محتوى ديناميكي"));
                out.add(grid("وعاء", R.drawable.tb_tr_vessel));
                out.add(grid("عجلة هوائية", R.drawable.tb_tr_wheel));
                out.add(grid("ناقل", R.drawable.tb_tr_conveyor));
                out.add(grid("تدوير", R.drawable.tb_tr_rotate));
                out.add(grid("نافذة", R.drawable.tb_tr_window));
                out.add(grid("مدار", R.drawable.tb_tr_orbit));
                out.add(grid("طيران من خلال", R.drawable.tb_tr_fly_through));
                return out;
            }
            default:
                return new ArrayList<>();
        }
    }

    /** The same item, marked as the one his picture shows chosen. */
    private static Item chosen(Item item) {
        item.selected = true;
        return item;
    }

    /** The line a tab that is not drawn yet says. */
    public static String tabNote(int tab) {
        return tab <= 4 ? null : "لم يُبنَ هذا التبويب بعد";
    }
}
