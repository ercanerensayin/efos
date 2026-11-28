package org.efosofis.mobile;

import java.util.ArrayList;
import java.util.Collections;
import java.util.Comparator;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipFile;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * Office grafik parçalarını (chartN.xml) okuyan saf Java motor (masaüstündeki
 * core/chart_engine.py'nin karşılığı). Çizim ChartViews.java'dadır; bu sınıf Android'e
 * bağlı değildir ve JVM'de test edilir.
 *
 * <p>Desteklenen türler: sütun/çubuk (kümelenmiş, yığılmış, %100), çizgi, alan, pasta,
 * halka. Diğerleri "unsupported" olarak işaretlenir ve yer tutucu çizilir. Grafik
 * salt okunurdur; dosyadaki parçaya dokunulmaz.</p>
 */
public final class ChartEngine {

    static final String C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    static final String A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static final String R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static final String P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static final String[] DEFAULT_ACCENTS = {"4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"};

    private ChartEngine() {}

    /** c:f hücre aralığını değer listesine çeviren çözümleyici (null: bilinmiyor). */
    public interface Resolver {
        List<String> resolve(String ref);

        /** true: önbellek dolu olsa bile hücre değerleri kullanılır (canlı tablo). */
        boolean prefer();
    }

    public static final class Series {
        public String name = "";
        public final List<Double> values = new ArrayList<Double>();
        public int color = 0xFF4472C4;
        public final Map<Integer, Integer> pointColors = new HashMap<Integer, Integer>();
        public boolean showValue;
        public boolean showPercent;
        public boolean marker = true;
    }

    public static final class Group {
        public String kind = "bar"; // bar, line, area, pie, doughnut
        public boolean horizontal;
        public String grouping = "clustered";
        public int gapWidth = 150;
        public int overlap = 0;
        public int holeSize = 50;
        public boolean varyColors;
        public final List<Series> series = new ArrayList<Series>();
    }

    public static final class Model {
        public String kind = "unsupported";
        public String title = "";
        public String unsupportedName = "";
        public String legendPos = "r";
        public String valueFormat = "";
        public final List<String> categories = new ArrayList<String>();
        public final List<Group> groups = new ArrayList<Group>();
        public String[] accents = DEFAULT_ACCENTS;

        public boolean supported() {
            return !"unsupported".equals(kind);
        }

        public List<Series> allSeries() {
            List<Series> out = new ArrayList<Series>();
            for (Group g : groups) out.addAll(g.series);
            return out;
        }

        public int pointColor(Series s, int i) {
            Integer pc = s.pointColors.get(i);
            if (pc != null) return pc;
            Group g = groups.isEmpty() ? null : groups.get(0);
            if (g != null && ("pie".equals(g.kind) || "doughnut".equals(g.kind) || g.varyColors)) {
                return seriesDefaultColor(i, accents);
            }
            return s.color;
        }

        public String typeLabel() {
            if (!supported()) return unsupportedName.isEmpty() ? "bilinmeyen tür" : unsupportedName;
            Group g = groups.get(0);
            String label;
            if ("bar".equals(g.kind)) label = g.horizontal ? "çubuk" : "sütun";
            else if ("line".equals(g.kind)) label = "çizgi";
            else if ("area".equals(g.kind)) label = "alan";
            else if ("pie".equals(g.kind)) label = "pasta";
            else label = "halka";
            if ("stacked".equals(g.grouping) && !"line".equals(g.kind)) label = "yığılmış " + label;
            if ("percentStacked".equals(g.grouping) && !"line".equals(g.kind)) label = "%100 yığılmış " + label;
            return label;
        }
    }

    // ==================== Renkler ====================

    static int argb(String hex) {
        try {
            return 0xFF000000 | Integer.parseInt(hex, 16);
        } catch (Exception ex) {
            return 0xFF4472C4;
        }
    }

    static String applyLum(String hex, Element el) {
        int rgb;
        try {
            rgb = Integer.parseInt(hex, 16);
        } catch (NumberFormatException ex) {
            return hex;
        }
        float r = ((rgb >> 16) & 255) / 255f, g = ((rgb >> 8) & 255) / 255f, b = (rgb & 255) / 255f;
        float max = Math.max(r, Math.max(g, b)), min = Math.min(r, Math.min(g, b));
        float l = (max + min) / 2f, h = 0f, s = 0f;
        if (max != min) {
            float d = max - min;
            s = l > 0.5f ? d / (2f - max - min) : d / (max + min);
            if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
            else if (max == g) h = (b - r) / d + 2;
            else h = (r - g) / d + 4;
            h /= 6f;
        }
        boolean changed = false;
        if (el != null) {
            for (Node n = el.getFirstChild(); n != null; n = n.getNextSibling()) {
                if (!(n instanceof Element)) continue;
                String ln = n.getLocalName();
                float v;
                try {
                    v = Integer.parseInt(((Element) n).getAttribute("val")) / 100000f;
                } catch (NumberFormatException ex) {
                    continue;
                }
                if ("lumMod".equals(ln) || "shade".equals(ln)) {
                    l *= v;
                    changed = true;
                } else if ("lumOff".equals(ln)) {
                    l += v;
                    changed = true;
                } else if ("tint".equals(ln)) {
                    l = l + (1 - l) * (1 - v);
                    changed = true;
                }
            }
        }
        if (!changed) return hex.toUpperCase(Locale.ROOT);
        l = Math.max(0f, Math.min(1f, l));
        float q = l < 0.5f ? l * (1 + s) : l + s - l * s;
        float p = 2 * l - q;
        int rr = Math.round(hue(p, q, h + 1f / 3) * 255), gg = Math.round(hue(p, q, h) * 255),
                bb = Math.round(hue(p, q, h - 1f / 3) * 255);
        if (s == 0) rr = gg = bb = Math.round(l * 255);
        return String.format(Locale.ROOT, "%02X%02X%02X", rr, gg, bb);
    }

    private static float hue(float p, float q, float t) {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        if (t < 1f / 6) return p + (q - p) * 6 * t;
        if (t < 1f / 2) return q;
        if (t < 2f / 3) return p + (q - p) * (2f / 3 - t) * 6;
        return p;
    }

    static int seriesDefaultColor(int index, String[] accents) {
        String[] acc = accents == null || accents.length == 0 ? DEFAULT_ACCENTS : accents;
        String base = acc[index % acc.length];
        int cycle = index / acc.length;
        if (cycle == 0) return argb(base);
        try {
            Document d = OfficeEngines.parseXml(("<x xmlns:a=\"" + A_NS + "\"><a:lumMod val=\""
                    + (cycle % 2 == 1 ? "60000" : "80000") + "\"/>" + (cycle % 2 == 0 ? "<a:lumOff val=\"20000\"/>" : "")
                    + "</x>").getBytes("UTF-8"));
            return argb(applyLum(base, d.getDocumentElement()));
        } catch (Exception ex) {
            return argb(base);
        }
    }

    static String colorFrom(Element el, String[] accents) {
        if (el == null) return null;
        for (Element c : all(el)) {
            String ln = c.getLocalName();
            if ("srgbClr".equals(ln) && !c.getAttribute("val").isEmpty()) {
                return applyLum(c.getAttribute("val"), c);
            }
            if ("schemeClr".equals(ln)) {
                String name = c.getAttribute("val");
                String base = null;
                if (name.startsWith("accent")) {
                    try {
                        int idx = Integer.parseInt(name.substring(6)) - 1;
                        if (idx >= 0 && idx < accents.length) base = accents[idx];
                    } catch (NumberFormatException ignored) {}
                } else if ("tx1".equals(name) || "dk1".equals(name)) base = "000000";
                else if ("bg1".equals(name) || "lt1".equals(name)) base = "FFFFFF";
                else if ("tx2".equals(name) || "dk2".equals(name)) base = "44546A";
                else if ("bg2".equals(name) || "lt2".equals(name)) base = "E7E6E6";
                if (base != null) return applyLum(base, c);
            }
            if ("sysClr".equals(ln) && !c.getAttribute("lastClr").isEmpty()) return c.getAttribute("lastClr");
        }
        return null;
    }

    private static Integer fillColor(Element spPr, String[] accents, boolean preferLine) {
        if (spPr == null) return null;
        Element ln = child(spPr, A_NS, "ln");
        Element[] order = preferLine ? new Element[]{ln, spPr} : new Element[]{spPr, ln};
        for (Element base : order) {
            if (base == null) continue;
            Element fill = child(base, A_NS, "solidFill");
            if (fill == null) fill = child(base, A_NS, "gradFill");
            if (fill != null) {
                String c = colorFrom(fill, accents);
                if (c != null) return argb(c);
            }
        }
        return null;
    }

    public static String[] themeAccents(byte[] themeXml) {
        String[] out = DEFAULT_ACCENTS.clone();
        if (themeXml == null) return out;
        try {
            Document d = OfficeEngines.parseXml(themeXml);
            List<Element> schemes = OfficeEngines.descendants(d.getDocumentElement(), A_NS, "clrScheme");
            if (schemes.isEmpty()) return out;
            Element scheme = schemes.get(0);
            for (int i = 1; i <= 6; i++) {
                Element acc = child(scheme, A_NS, "accent" + i);
                if (acc == null) continue;
                Element srgb = child(acc, A_NS, "srgbClr");
                Element sys = child(acc, A_NS, "sysClr");
                if (srgb != null) out[i - 1] = srgb.getAttribute("val").toUpperCase(Locale.ROOT);
                else if (sys != null) out[i - 1] = sys.getAttribute("lastClr").toUpperCase(Locale.ROOT);
            }
        } catch (Exception ignored) {}
        return out;
    }

    public static String[] themeAccents(ZipFile zf) {
        for (String cand : new String[]{"ppt/theme/theme1.xml", "xl/theme/theme1.xml", "word/theme/theme1.xml"}) {
            if (zf.getEntry(cand) != null) {
                try {
                    return themeAccents(OfficeEngines.readEntry(zf, cand));
                } catch (Exception ignored) {}
            }
        }
        return DEFAULT_ACCENTS.clone();
    }

    // ==================== Ayrıştırma ====================

    private static Element child(Element parent, String ns, String local) {
        return parent == null ? null : OfficeEngines.firstChild(parent, ns, local);
    }

    private static List<Element> all(Element root) {
        List<Element> out = new ArrayList<Element>();
        collect(root, out);
        return out;
    }

    private static void collect(Element e, List<Element> out) {
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element) {
                out.add((Element) n);
                collect((Element) n, out);
            }
        }
    }

    private static String val(Element el, String local, String def) {
        Element c = child(el, C_NS, local);
        if (c == null || !c.hasAttribute("val")) return def;
        return c.getAttribute("val");
    }

    private static List<String> cachePoints(Element cache, String[] fmtOut) {
        List<String> out = new ArrayList<String>();
        if (cache == null) return out;
        int count = 0;
        try {
            count = Integer.parseInt(val(cache, "ptCount", "0"));
        } catch (NumberFormatException ignored) {}
        Map<Integer, String> pts = new HashMap<Integer, String>();
        int max = -1;
        for (Element pt : OfficeEngines.children(cache, C_NS, "pt")) {
            int idx;
            try {
                idx = Integer.parseInt(pt.getAttribute("idx"));
            } catch (NumberFormatException ex) {
                continue;
            }
            Element v = child(pt, C_NS, "v");
            pts.put(idx, v == null ? "" : v.getTextContent());
            max = Math.max(max, idx);
        }
        int n = Math.max(count, max + 1);
        for (int i = 0; i < n; i++) out.add(pts.get(i));
        Element fc = child(cache, C_NS, "formatCode");
        if (fmtOut != null && fc != null) fmtOut[0] = fc.getTextContent();
        return out;
    }

    private static boolean allBlank(List<String> pts) {
        for (String p : pts) if (p != null && !p.isEmpty()) return false;
        return true;
    }

    private static List<String> refPoints(Element ref, Resolver resolver, String[] fmtOut) {
        List<String> empty = new ArrayList<String>();
        if (ref == null) return empty;
        String ln = ref.getLocalName();
        if ("strLit".equals(ln) || "numLit".equals(ln)) return cachePoints(ref, fmtOut);
        Element f = child(ref, C_NS, "f");
        if (resolver != null && resolver.prefer() && f != null) {
            List<String> live = resolver.resolve(f.getTextContent().trim());
            if (live != null) {
                Element cache = child(ref, C_NS, "numCache");
                if (cache == null) cache = child(ref, C_NS, "strCache");
                cachePoints(cache, fmtOut);
                return live;
            }
        }
        if ("multiLvlStrRef".equals(ln)) {
            Element mc = child(ref, C_NS, "multiLvlStrCache");
            Element lvl = child(mc, C_NS, "lvl");
            if (lvl != null) {
                List<String> pts = cachePoints(lvl, null);
                int n = pts.size();
                try {
                    n = Math.max(n, Integer.parseInt(val(mc, "ptCount", "0")));
                } catch (NumberFormatException ignored) {}
                while (pts.size() < n) pts.add(null);
                if (!allBlank(pts)) return pts;
            }
        }
        Element cache = child(ref, C_NS, "numCache");
        if (cache == null) cache = child(ref, C_NS, "strCache");
        List<String> pts = cachePoints(cache, fmtOut);
        if ((pts.isEmpty() || allBlank(pts)) && resolver != null && f != null) {
            List<String> res = resolver.resolve(f.getTextContent().trim());
            if (res != null) return res;
        }
        return pts;
    }

    static Double toDouble(String v) {
        if (v == null || v.trim().isEmpty()) return null;
        try {
            return Double.parseDouble(v.trim());
        } catch (NumberFormatException ex) {
            return null;
        }
    }

    private static boolean looksLikeDate(String fmt) {
        if (fmt == null) return false;
        String f = fmt.toLowerCase(Locale.ROOT).replaceAll("\"[^\"]*\"|\\[[^\\]]*\\]", "");
        return !f.isEmpty() && (f.contains("d") || f.contains("y")) && !f.contains("general");
    }

    private static String fmtCategory(String raw, String fmt) {
        if (raw == null) return "";
        Double d = toDouble(raw);
        if (d != null && looksLikeDate(fmt)) {
            java.util.Calendar cal = java.util.Calendar.getInstance(java.util.TimeZone.getTimeZone("UTC"), Locale.ROOT);
            cal.clear();
            cal.set(1899, java.util.Calendar.DECEMBER, 30);
            cal.add(java.util.Calendar.DAY_OF_MONTH, (int) Math.floor(d));
            return String.format(Locale.ROOT, "%02d.%02d.%04d", cal.get(java.util.Calendar.DAY_OF_MONTH),
                    cal.get(java.util.Calendar.MONTH) + 1, cal.get(java.util.Calendar.YEAR));
        }
        if (d != null && raw.trim().matches("-?\\d+(\\.\\d+)?([eE][+-]?\\d+)?")) {
            return formatNumber(d, -1, false, fmt != null && fmt.contains("#,#"));
        }
        return raw;
    }

    private static boolean[] dlblFlags(Element dl, boolean[] def) {
        if (dl == null) return def;
        if ("1".equals(val(dl, "delete", "0")) || "true".equals(val(dl, "delete", "0"))) return new boolean[]{false, false};
        String sv = val(dl, "showVal", null), sp = val(dl, "showPercent", null);
        return new boolean[]{sv == null ? def[0] : ("1".equals(sv) || "true".equals(sv)),
                sp == null ? def[1] : ("1".equals(sp) || "true".equals(sp))};
    }

    private static String richText(Element el) {
        if (el == null) return "";
        StringBuilder sb = new StringBuilder();
        for (Element p : OfficeEngines.descendants(el, A_NS, "p")) {
            StringBuilder line = new StringBuilder();
            for (Element t : OfficeEngines.descendants(p, A_NS, "t")) line.append(t.getTextContent());
            if (line.length() > 0) {
                if (sb.length() > 0) sb.append(' ');
                sb.append(line);
            }
        }
        return sb.toString().trim();
    }

    public static Model parse(byte[] xml, String[] accents, Resolver resolver) {
        Model m = new Model();
        m.accents = accents == null ? DEFAULT_ACCENTS : accents;
        Document doc;
        try {
            doc = OfficeEngines.parseXml(xml);
        } catch (Exception ex) {
            m.unsupportedName = "okunamayan grafik";
            return m;
        }
        Element root = doc.getDocumentElement();
        if (!C_NS.equals(root.getNamespaceURI())) {
            m.unsupportedName = "Office 2016 grafiği";
            for (Element t : OfficeEngines.descendants(root, A_NS, "t")) m.title += t.getTextContent();
            return m;
        }
        Element chart = child(root, C_NS, "chart");
        if (chart == null) {
            m.unsupportedName = "boş grafik";
            return m;
        }
        Element titleEl = child(chart, C_NS, "title");
        boolean autoDeleted = "1".equals(val(chart, "autoTitleDeleted", "0")) || "true".equals(val(chart, "autoTitleDeleted", "0"));
        if (titleEl != null) {
            m.title = richText(child(titleEl, C_NS, "tx"));
            if (m.title.isEmpty()) {
                List<Element> refs = OfficeEngines.descendants(titleEl, C_NS, "strRef");
                if (!refs.isEmpty()) {
                    StringBuilder sb = new StringBuilder();
                    for (String p : refPoints(refs.get(0), resolver, null)) if (p != null) sb.append(p).append(' ');
                    m.title = sb.toString().trim();
                }
            }
        }
        Element legend = child(chart, C_NS, "legend");
        m.legendPos = legend == null ? null : val(legend, "legendPos", "r");
        Element plot = child(chart, C_NS, "plotArea");
        if (plot == null) return m;

        String unsupportedSeen = "";
        for (Node n = plot.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (!(n instanceof Element)) continue;
            Element ge = (Element) n;
            String tag = ge.getLocalName();
            String kind = null;
            if ("barChart".equals(tag) || "bar3DChart".equals(tag)) kind = "bar";
            else if ("lineChart".equals(tag) || "line3DChart".equals(tag) || "stockChart".equals(tag)) kind = "line";
            else if ("areaChart".equals(tag) || "area3DChart".equals(tag)) kind = "area";
            else if ("pieChart".equals(tag) || "pie3DChart".equals(tag) || "ofPieChart".equals(tag)) kind = "pie";
            else if ("doughnutChart".equals(tag)) kind = "doughnut";
            else if ("scatterChart".equals(tag)) unsupportedSeen = unsupportedSeen.isEmpty() ? "dağılım" : unsupportedSeen;
            else if ("bubbleChart".equals(tag)) unsupportedSeen = unsupportedSeen.isEmpty() ? "baloncuk" : unsupportedSeen;
            else if ("radarChart".equals(tag)) unsupportedSeen = unsupportedSeen.isEmpty() ? "radar" : unsupportedSeen;
            else if (tag != null && tag.startsWith("surface")) unsupportedSeen = unsupportedSeen.isEmpty() ? "yüzey" : unsupportedSeen;
            if (kind == null) continue;
            Group g = new Group();
            g.kind = kind;
            g.horizontal = "bar".equals(val(ge, "barDir", "col"));
            g.grouping = val(ge, "grouping", "bar".equals(kind) ? "clustered" : "standard");
            try {
                g.gapWidth = Integer.parseInt(val(ge, "gapWidth", "150"));
                g.overlap = Integer.parseInt(val(ge, "overlap", "0"));
                g.holeSize = Integer.parseInt(val(ge, "holeSize", "50"));
            } catch (NumberFormatException ignored) {}
            g.varyColors = "1".equals(val(ge, "varyColors", "0")) || "true".equals(val(ge, "varyColors", "0"));
            boolean[] gl = dlblFlags(child(ge, C_NS, "dLbls"), new boolean[]{false, false});
            List<Element> sers = OfficeEngines.children(ge, C_NS, "ser");
            Collections.sort(sers, new Comparator<Element>() {
                @Override
                public int compare(Element a, Element b) {
                    return Integer.compare(intVal(a, "order"), intVal(b, "order"));
                }
            });
            for (Element ser : sers) {
                int idx = intVal(ser, "idx");
                Series s = new Series();
                Element tx = child(ser, C_NS, "tx");
                if (tx != null) {
                    Element v = child(tx, C_NS, "v");
                    if (v != null) s.name = v.getTextContent();
                    else {
                        StringBuilder sb = new StringBuilder();
                        for (String p : refPoints(child(tx, C_NS, "strRef"), resolver, null)) if (p != null) sb.append(p).append(' ');
                        s.name = sb.toString().trim();
                    }
                }
                if (s.name.isEmpty()) s.name = "Seri " + (idx + 1);
                Element valEl = child(ser, C_NS, "val");
                String[] vfmt = {""};
                if (valEl != null) {
                    Element first = firstElement(valEl);
                    for (String p : refPoints(first, resolver, vfmt)) s.values.add(toDouble(p));
                }
                if (m.valueFormat.isEmpty() && vfmt[0] != null) m.valueFormat = vfmt[0];
                Element cat = child(ser, C_NS, "cat");
                if (cat != null && m.categories.isEmpty()) {
                    String[] cfmt = {""};
                    for (String p : refPoints(firstElement(cat), resolver, cfmt)) m.categories.add(fmtCategory(p, cfmt[0]));
                }
                Element spPr = child(ser, C_NS, "spPr");
                Integer col = fillColor(spPr, m.accents, "line".equals(kind));
                if (col == null && "line".equals(kind)) {
                    Element mk = child(ser, C_NS, "marker");
                    col = fillColor(child(mk, C_NS, "spPr"), m.accents, false);
                }
                s.color = col != null ? col : seriesDefaultColor(idx, m.accents);
                for (Element dpt : OfficeEngines.children(ser, C_NS, "dPt")) {
                    Integer pc = fillColor(child(dpt, C_NS, "spPr"), m.accents, false);
                    if (pc != null) s.pointColors.put(intVal(dpt, "idx"), pc);
                }
                boolean[] fl = dlblFlags(child(ser, C_NS, "dLbls"), gl);
                s.showValue = fl[0];
                s.showPercent = fl[1];
                Element mk = child(ser, C_NS, "marker");
                if (mk != null && "none".equals(val(mk, "symbol", ""))) s.marker = false;
                g.series.add(s);
            }
            if (!g.series.isEmpty()) m.groups.add(g);
        }
        if (m.groups.isEmpty()) {
            m.kind = "unsupported";
            m.unsupportedName = unsupportedSeen.isEmpty() ? "bilinmeyen tür" : unsupportedSeen;
            return m;
        }
        m.kind = m.groups.get(0).kind;
        if ("pie".equals(m.kind) || "doughnut".equals(m.kind)) {
            while (m.groups.size() > 1) m.groups.remove(1);
        } else {
            for (int i = m.groups.size() - 1; i >= 0; i--) {
                String k = m.groups.get(i).kind;
                if ("pie".equals(k) || "doughnut".equals(k)) m.groups.remove(i);
            }
        }
        int n = 0;
        for (Series s : m.allSeries()) n = Math.max(n, s.values.size());
        while (m.categories.size() < n) m.categories.add(String.valueOf(m.categories.size() + 1));
        Element atd = child(chart, C_NS, "autoTitleDeleted");
        if (m.title.isEmpty() && m.allSeries().size() == 1 && !autoDeleted && (titleEl != null || atd != null)) {
            m.title = m.allSeries().get(0).name;
        }
        return m;
    }

    private static Element firstElement(Element parent) {
        for (Node n = parent.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element) return (Element) n;
        }
        return null;
    }

    private static int intVal(Element el, String local) {
        try {
            return Integer.parseInt(val(el, local, "0"));
        } catch (NumberFormatException ex) {
            return 0;
        }
    }

    // ==================== Hücre başvuruları ====================

    private static final Pattern REF = Pattern.compile(
            "^\\(?(?:'((?:[^']|'')+)'|([^!']+))!\\$?([A-Z]{1,3})\\$?(\\d+)(?::\\$?([A-Z]{1,3})\\$?(\\d+))?\\)?$");

    /** 'Sayfa 1'!$B$2:$B$6 -> {sayfa, r1, c1, r2, c2} (0 tabanlı satır/sütun). */
    public static Object[] parseRef(String ref) {
        Matcher m = REF.matcher(ref.trim());
        if (!m.matches()) return null;
        String sheet = m.group(1) != null ? m.group(1).replace("''", "'") : m.group(2);
        int c1 = colIndex(m.group(3)), r1 = Integer.parseInt(m.group(4)) - 1;
        int c2 = m.group(5) != null ? colIndex(m.group(5)) : c1;
        int r2 = m.group(6) != null ? Integer.parseInt(m.group(6)) - 1 : r1;
        return new Object[]{sheet, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2)};
    }

    static int colIndex(String letters) {
        int n = 0;
        for (int i = 0; i < letters.length(); i++) n = n * 26 + (letters.charAt(i) - 'A' + 1);
        return n - 1;
    }

    // ==================== Sayı biçimi ====================

    public static String formatNumber(double v, int decimals, boolean percent, boolean grouping) {
        if (Double.isNaN(v) || Double.isInfinite(v)) return "";
        if (percent) {
            double x = v * 100;
            int d = Math.abs(x - Math.rint(x)) < 1e-9 ? 0 : 1;
            return "%" + formatNumber(x, d, false, false);
        }
        if (decimals < 0) {
            if (Math.abs(v - Math.rint(v)) < 1e-9) decimals = 0;
            else if (Math.abs(v) >= 100) decimals = 1;
            else decimals = 2;
        }
        java.math.BigDecimal bd = java.math.BigDecimal.valueOf(Math.abs(v)).setScale(decimals, java.math.RoundingMode.HALF_UP);
        String plain = bd.toPlainString();
        String intPart = plain, frac = "";
        int dot = plain.indexOf('.');
        if (dot >= 0) {
            intPart = plain.substring(0, dot);
            frac = plain.substring(dot + 1).replaceAll("0+$", "");
        }
        if (grouping) {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < intPart.length(); i++) {
                if (i > 0 && (intPart.length() - i) % 3 == 0) sb.append('.');
                sb.append(intPart.charAt(i));
            }
            intPart = sb.toString();
        }
        String out = frac.isEmpty() ? intPart : intPart + "," + frac;
        boolean zero = bd.signum() == 0;
        return (v < 0 && !zero ? "-" : "") + out;
    }

    public static List<Double> niceTicks(double lo, double hi, int target) {
        if (lo == hi) hi = lo + (Math.abs(lo) > 0 ? Math.abs(lo) : 1);
        double raw = (hi - lo) / Math.max(target, 1);
        double mag = Math.pow(10, Math.floor(Math.log10(raw)));
        double step = mag;
        for (double mm : new double[]{1, 2, 2.5, 5, 10}) {
            if (raw <= mm * mag) {
                step = mm * mag;
                break;
            }
        }
        double start = Math.floor(lo / step) * step, end = Math.ceil(hi / step) * step;
        List<Double> ticks = new ArrayList<Double>();
        for (double x = start; x <= end + step * 1e-9 && ticks.size() < 50; x += step) {
            ticks.add(Math.round(x * 1e10) / 1e10);
        }
        return ticks;
    }

    /** Her seri için (başlangıç, bitiş) çiftleri; yığılmışsa üst üste. */
    public static double[][][] stack(Group g, int ncat) {
        double[][][] out = new double[g.series.size()][ncat][2];
        double[] pos = new double[ncat], neg = new double[ncat], tot = new double[ncat];
        boolean pct = "percentStacked".equals(g.grouping);
        boolean stacked = pct || "stacked".equals(g.grouping);
        if (pct) {
            for (int i = 0; i < ncat; i++) {
                for (Series s : g.series) {
                    Double v = i < s.values.size() ? s.values.get(i) : null;
                    tot[i] += v == null ? 0 : Math.abs(v);
                }
                if (tot[i] == 0) tot[i] = 1;
            }
        }
        for (int si = 0; si < g.series.size(); si++) {
            Series s = g.series.get(si);
            for (int i = 0; i < ncat; i++) {
                Double vv = i < s.values.size() ? s.values.get(i) : null;
                double v = vv == null ? 0 : vv;
                if (pct) v /= tot[i];
                if (stacked) {
                    if (v >= 0) {
                        out[si][i][0] = pos[i];
                        pos[i] += v;
                        out[si][i][1] = pos[i];
                    } else {
                        out[si][i][0] = neg[i];
                        neg[i] += v;
                        out[si][i][1] = neg[i];
                    }
                } else {
                    out[si][i][0] = 0;
                    out[si][i][1] = v;
                }
            }
        }
        return out;
    }

    // ==================== Paketlerdeki grafikler ====================

    /** Bir parçanın (belge, slayt, çizim) ilişkili grafik parçaları, belge sırasıyla. */
    public static List<String> chartPathsOf(ZipFile zf, String partPath) throws Exception {
        List<String> out = new ArrayList<String>();
        byte[] xml = OfficeEngines.readEntry(zf, partPath);
        if (xml == null) return out;
        Map<String, String[]> rels = OfficeEngines.relsOf(zf, partPath);
        Document doc = OfficeEngines.parseXml(xml);
        for (Element c : OfficeEngines.descendants(doc.getDocumentElement(), C_NS, "chart")) {
            String[] rel = rels.get(c.getAttributeNS(R_NS, "id"));
            if (rel != null && rel[1].endsWith("/chart") && zf.getEntry(rel[0]) != null) out.add(rel[0]);
        }
        return out;
    }

    public static Model load(ZipFile zf, String chartPath, String[] accents, Resolver resolver) {
        try {
            return parse(OfficeEngines.readEntry(zf, chartPath), accents, resolver);
        } catch (Exception ex) {
            Model m = new Model();
            m.unsupportedName = "okunamayan grafik";
            return m;
        }
    }
}
