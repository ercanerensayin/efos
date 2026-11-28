package org.efosofis.mobile;

import android.content.Context;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.DashPathEffect;
import android.graphics.Paint;
import android.graphics.Path;
import android.graphics.RectF;
import android.graphics.Typeface;
import android.text.Layout;
import android.text.StaticLayout;
import android.text.TextPaint;
import android.text.TextUtils;
import android.view.View;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * Grafik ve slayt çizimleri (Android Canvas). Masaüstündeki chart_engine.render_chart ve
 * ui/slide_render.py'nin karşılığıdır; veri modeli ChartEngine ve OfficeEngines'tedir.
 */
public final class ChartViews {

    private ChartViews() {}

    // ==================== Grafik görünümü ====================

    /** Tek bir grafiği kart içinde gösteren görünüm (yükseklik = genişlik x 0,62). */
    public static final class ChartView extends View {
        private ChartEngine.Model model;
        private boolean dark;

        public ChartView(Context ctx) {
            super(ctx);
        }

        public void setModel(ChartEngine.Model m, boolean darkMode) {
            model = m;
            dark = darkMode;
            invalidate();
        }

        @Override
        protected void onMeasure(int widthSpec, int heightSpec) {
            int w = MeasureSpec.getSize(widthSpec);
            setMeasuredDimension(w, (int) (w * 0.62f));
        }

        @Override
        protected void onDraw(Canvas c) {
            if (model == null) return;
            float d = getResources().getDisplayMetrics().density;
            drawChart(c, new RectF(0, 0, getWidth(), getHeight()), model, dark, d);
        }
    }

    // ==================== Ortak çizim ====================

    private static Paint fill(int color) {
        Paint p = new Paint(Paint.ANTI_ALIAS_FLAG);
        p.setStyle(Paint.Style.FILL);
        p.setColor(color);
        return p;
    }

    private static Paint stroke(int color, float width) {
        Paint p = new Paint(Paint.ANTI_ALIAS_FLAG);
        p.setStyle(Paint.Style.STROKE);
        p.setColor(color);
        p.setStrokeWidth(width);
        p.setStrokeCap(Paint.Cap.ROUND);
        p.setStrokeJoin(Paint.Join.ROUND);
        return p;
    }

    private static TextPaint text(int color, float size, boolean bold) {
        TextPaint p = new TextPaint(Paint.ANTI_ALIAS_FLAG);
        p.setColor(color);
        p.setTextSize(size);
        if (bold) p.setTypeface(Typeface.DEFAULT_BOLD);
        return p;
    }

    private static String ellipsize(String s, TextPaint p, float w) {
        return TextUtils.ellipsize(s == null ? "" : s, p, Math.max(w, 1), TextUtils.TruncateAt.END).toString();
    }

    private static void drawCentered(Canvas c, String s, float cx, float cy, TextPaint p) {
        float w = p.measureText(s);
        Paint.FontMetrics fm = p.getFontMetrics();
        c.drawText(s, cx - w / 2, cy - (fm.ascent + fm.descent) / 2, p);
    }

    /** Grafiği r dikdörtgenine çizer. */
    public static void drawChart(Canvas c, RectF r, ChartEngine.Model m, boolean dark, float density) {
        int bg = dark ? 0xFF1F2430 : Color.WHITE;
        int fg = dark ? 0xFFE5E7EB : 0xFF334155;
        int grid = dark ? 0xFF3B4252 : 0xFFE2E8F0;
        c.drawRect(r, fill(bg));
        float base = Math.max(8f * density * 0.9f, Math.min(r.width(), r.height()) / 26f);
        RectF area = new RectF(r.left + base * 0.6f, r.top + base * 0.6f, r.right - base * 0.6f, r.bottom - base * 0.6f);
        if (m.title != null && !m.title.isEmpty()) {
            TextPaint tp = text(fg, base * 1.3f, true);
            drawCentered(c, ellipsize(m.title, tp, area.width()), area.centerX(), area.top + base * 0.8f, tp);
            area.top += base * 1.9f;
        }
        TextPaint lp = text(fg, base, false);
        if (!m.supported()) {
            Paint dash = stroke(grid, density * 1.5f);
            dash.setPathEffect(new DashPathEffect(new float[]{8 * density, 6 * density}, 0));
            c.drawRoundRect(area, 8 * density, 8 * density, dash);
            drawCentered(c, "Grafik (" + m.typeLabel() + ")", area.centerX(), area.centerY() - base, lp);
            drawCentered(c, "Bu tür henüz çizilemiyor; dosyada korunuyor.", area.centerX(), area.centerY() + base * 0.6f, lp);
            return;
        }
        // Lejant
        List<String> names = new ArrayList<String>();
        List<Integer> colors = new ArrayList<Integer>();
        boolean pie = "pie".equals(m.kind) || "doughnut".equals(m.kind);
        if (pie) {
            ChartEngine.Series s0 = m.groups.get(0).series.get(0);
            for (int i = 0; i < s0.values.size(); i++) {
                names.add(i < m.categories.size() ? m.categories.get(i) : String.valueOf(i + 1));
                colors.add(m.pointColor(s0, i));
            }
        } else {
            for (ChartEngine.Series s : m.allSeries()) {
                names.add(s.name);
                colors.add(s.color);
            }
        }
        area = drawLegend(c, area, m.legendPos, names, colors, lp, base);
        if (pie) drawPie(c, area, m, bg, base);
        else drawAxes(c, area, m, fg, grid, base, density);
    }

    private static RectF drawLegend(Canvas c, RectF area, String pos, List<String> names, List<Integer> colors,
                                    TextPaint lp, float base) {
        if (pos == null || names.isEmpty()) return area;
        float sw = base * 0.75f, pad = base * 0.45f, lh = base * 1.4f;
        if ("r".equals(pos) || "l".equals(pos) || "tr".equals(pos)) {
            float maxW = 0;
            for (String n : names) maxW = Math.max(maxW, lp.measureText(n));
            float w = Math.min(area.width() * 0.34f, maxW + sw + pad * 3);
            float x = "l".equals(pos) ? area.left : area.right - w;
            float total = lh * names.size();
            float y = "tr".equals(pos) ? area.top : area.top + Math.max(0, (area.height() - total) / 2);
            for (int i = 0; i < names.size() && y + lh <= area.bottom + 1; i++) {
                c.drawRect(x + pad, y + (lh - sw) / 2, x + pad + sw, y + (lh + sw) / 2, fill(colors.get(i)));
                c.drawText(ellipsize(names.get(i), lp, w - sw - pad * 3), x + pad * 2 + sw, y + lh * 0.7f, lp);
                y += lh;
            }
            return "l".equals(pos) ? new RectF(area.left + w, area.top, area.right, area.bottom)
                    : new RectF(area.left, area.top, area.right - w, area.bottom);
        }
        // üst / alt
        float total = 0;
        float[] widths = new float[names.size()];
        for (int i = 0; i < names.size(); i++) {
            widths[i] = sw + pad + Math.min(lp.measureText(names.get(i)), area.width() * 0.5f) + pad * 2;
            total += widths[i];
        }
        int lines = Math.max(1, Math.min(3, (int) Math.ceil(total / Math.max(area.width(), 1))));
        float blockH = lh * lines;
        float y = "b".equals(pos) ? area.bottom - blockH : area.top;
        float x = area.left + Math.max(0, (area.width() - Math.min(total, area.width())) / 2);
        for (int i = 0; i < names.size(); i++) {
            if (x + widths[i] > area.right + 1) {
                y += lh;
                x = area.left;
                if (y + lh > ("b".equals(pos) ? area.bottom : area.top + blockH) + 1) break;
            }
            c.drawRect(x, y + (lh - sw) / 2, x + sw, y + (lh + sw) / 2, fill(colors.get(i)));
            c.drawText(ellipsize(names.get(i), lp, widths[i] - sw - pad * 2), x + sw + pad, y + lh * 0.7f, lp);
            x += widths[i];
        }
        return "b".equals(pos) ? new RectF(area.left, area.top, area.right, area.bottom - blockH - base * 0.3f)
                : new RectF(area.left, area.top + blockH + base * 0.3f, area.right, area.bottom);
    }

    private static void drawPie(Canvas c, RectF area, ChartEngine.Model m, int bg, float base) {
        ChartEngine.Group g = m.groups.get(0);
        ChartEngine.Series s = g.series.get(0);
        double total = 0;
        for (Double v : s.values) total += v == null ? 0 : Math.max(0, v);
        float side = Math.min(area.width(), area.height()) * 0.92f;
        if (side < 6) return;
        RectF circle = new RectF(area.centerX() - side / 2, area.centerY() - side / 2,
                area.centerX() + side / 2, area.centerY() + side / 2);
        if (total <= 0) {
            c.drawOval(circle, stroke(0xFF94A3B8, 2));
            return;
        }
        float start = -90f; // Office ilk dilimi saat 12'den, saat yönünde başlatır
        float hole = "doughnut".equals(g.kind) ? g.holeSize / 100f : 0f;
        Paint edge = stroke(bg, Math.max(1.5f, side / 200f));
        for (int i = 0; i < s.values.size(); i++) {
            Double vv = s.values.get(i);
            double v = vv == null ? 0 : Math.max(0, vv);
            if (v <= 0) continue;
            float sweep = (float) (360.0 * v / total);
            c.drawArc(circle, start, sweep, true, fill(m.pointColor(s, i)));
            c.drawArc(circle, start, sweep, true, edge);
            double frac = v / total;
            if ((s.showPercent || s.showValue) && frac >= 0.04) {
                double mid = Math.toRadians(start + sweep / 2);
                float rr = side / 2 * (hole > 0 ? (1 + hole) / 2 : 0.62f);
                float px = (float) (circle.centerX() + rr * Math.cos(mid));
                float py = (float) (circle.centerY() + rr * Math.sin(mid));
                StringBuilder label = new StringBuilder();
                if (s.showValue) label.append(ChartEngine.formatNumber(v, -1, false, true));
                if (s.showPercent) {
                    if (label.length() > 0) label.append("; ");
                    label.append(ChartEngine.formatNumber(frac, -1, true, false));
                }
                int col = m.pointColor(s, i);
                int lum = (int) (0.299 * Color.red(col) + 0.587 * Color.green(col) + 0.114 * Color.blue(col));
                drawCentered(c, label.toString(), px, py, text(lum < 160 ? Color.WHITE : 0xFF1F2937, base, false));
            }
            start += sweep;
        }
        if (hole > 0) {
            float r2 = side * hole / 2;
            c.drawCircle(circle.centerX(), circle.centerY(), r2, fill(bg));
        }
    }

    private static void drawAxes(Canvas c, RectF area, ChartEngine.Model m, int fg, int grid, float base, float density) {
        int ncat = Math.max(1, m.categories.size());
        for (ChartEngine.Series s : m.allSeries()) ncat = Math.max(ncat, s.values.size());
        boolean horizontal = false, percentAxis = true;
        for (ChartEngine.Group g : m.groups) {
            if ("bar".equals(g.kind) && g.horizontal) horizontal = true;
            if (!"percentStacked".equals(g.grouping)) percentAxis = false;
        }
        double lo = 0, hi = 0;
        for (ChartEngine.Group g : m.groups) {
            boolean stacked = "stacked".equals(g.grouping) || "percentStacked".equals(g.grouping);
            if (stacked) {
                double[][][] st = ChartEngine.stack(g, ncat);
                for (double[][] row : st) for (double[] ab : row) {
                    hi = Math.max(hi, Math.max(ab[0], ab[1]));
                    lo = Math.min(lo, Math.min(ab[0], ab[1]));
                }
            } else {
                for (ChartEngine.Series s : g.series) for (Double v : s.values) if (v != null) {
                    hi = Math.max(hi, v);
                    lo = Math.min(lo, v);
                }
            }
        }
        if (percentAxis) hi = Math.min(hi, 1.0);
        List<Double> ticks = ChartEngine.niceTicks(lo, hi, 5);
        final double vmin = ticks.get(0);
        double vmaxT = ticks.get(ticks.size() - 1);
        final double vmax = vmaxT == vmin ? vmin + 1 : vmaxT;
        boolean pct = percentAxis || (m.valueFormat != null && m.valueFormat.contains("%"));
        boolean grouping = (m.valueFormat != null && m.valueFormat.contains("#,#")) || Math.max(Math.abs(vmin), Math.abs(vmax)) >= 100000;
        TextPaint tp = text(fg, base, false);
        float labelW = 0;
        List<String> tl = new ArrayList<String>();
        for (Double t : ticks) {
            String s = ChartEngine.formatNumber(t, -1, pct, grouping);
            tl.add(s);
            labelW = Math.max(labelW, tp.measureText(s));
        }
        labelW += base * 0.5f;
        float fh = base * 1.25f;
        final RectF plot;
        if (horizontal) {
            float catW = 0;
            for (String s : m.categories) catW = Math.max(catW, tp.measureText(s));
            catW = Math.min(area.width() * 0.3f, catW + base * 0.6f);
            plot = new RectF(area.left + catW, area.top + base * 0.3f,
                    area.right - tp.measureText(tl.get(tl.size() - 1)) / 2 - base * 0.3f, area.bottom - fh - base * 0.4f);
        } else {
            plot = new RectF(area.left + labelW, area.top + base * 0.3f, area.right - base * 0.4f, area.bottom - fh - base * 0.4f);
        }
        if (plot.width() < 10 || plot.height() < 10) return;
        final boolean horiz = horizontal;
        Paint gp = stroke(grid, Math.max(1f, density * 0.7f));
        for (int i = 0; i < ticks.size(); i++) {
            float p = vpos(ticks.get(i), vmin, vmax, plot, horiz);
            if (horiz) {
                c.drawLine(p, plot.top, p, plot.bottom, gp);
                drawCentered(c, tl.get(i), p, plot.bottom + fh * 0.6f, tp);
            } else {
                c.drawLine(plot.left, p, plot.right, p, gp);
                String s = tl.get(i);
                c.drawText(s, plot.left - base * 0.4f - tp.measureText(s), p + base * 0.35f, tp);
            }
        }
        Paint ax = stroke(fg, Math.max(1f, density * 0.8f));
        float zero = vpos(vmin <= 0 && 0 <= vmax ? 0 : vmin, vmin, vmax, plot, horiz);
        if (horiz) c.drawLine(zero, plot.top, zero, plot.bottom, ax);
        else c.drawLine(plot.left, zero, plot.right, zero, ax);

        float band = (horiz ? plot.height() : plot.width()) / ncat;
        int step = 1;
        if (!horiz) {
            float need = 0;
            for (String s : m.categories) need = Math.max(need, tp.measureText(s));
            step = Math.max(1, (int) Math.ceil((need + base * 0.4f) / Math.max(band, 1)));
        } else {
            step = Math.max(1, (int) Math.ceil(fh / Math.max(band, 1)));
        }
        for (int i = 0; i < m.categories.size(); i += step) {
            String lab = m.categories.get(i);
            if (horiz) {
                float cy = plot.bottom - band * (i + 0.5f);
                String e = ellipsize(lab, tp, plot.left - area.left - base * 0.4f);
                c.drawText(e, plot.left - base * 0.4f - tp.measureText(e), cy + base * 0.35f, tp);
            } else {
                float cx = plot.left + band * (i + 0.5f);
                drawCentered(c, ellipsize(lab, tp, band * step), cx, plot.bottom + fh * 0.6f, tp);
            }
        }
        List<Object[]> labels = new ArrayList<Object[]>();
        c.save();
        c.clipRect(plot.left - 2, plot.top - 2, plot.right + 2, plot.bottom + 2);
        for (String pass : new String[]{"area", "bar", "line"}) {
            for (ChartEngine.Group g : m.groups) {
                if (!pass.equals(g.kind)) continue;
                double[][][] st = ChartEngine.stack(g, ncat);
                if ("bar".equals(g.kind)) drawBars(c, plot, g, st, ncat, band, vmin, vmax, horiz, labels);
                else if ("area".equals(g.kind)) drawArea(c, plot, g, st, ncat, band, vmin, vmax);
                else drawLines(c, plot, g, st, ncat, band, vmin, vmax, density, labels);
            }
        }
        c.restore();
        for (Object[] l : labels) {
            String s = (String) l[2];
            float x = (Float) l[0], y = (Float) l[1];
            boolean inside = (Boolean) l[3];
            if (inside) drawCentered(c, s, x, y, tp);
            else if (horiz) c.drawText(s, x + base * 0.3f, y + base * 0.35f, tp);
            else drawCentered(c, s, x, y - base * 0.7f, tp);
        }
    }

    private static float vpos(double v, double vmin, double vmax, RectF plot, boolean horizontal) {
        double f = (v - vmin) / (vmax - vmin);
        return horizontal ? (float) (plot.left + f * plot.width()) : (float) (plot.bottom - f * plot.height());
    }

    private static void drawBars(Canvas c, RectF plot, ChartEngine.Group g, double[][][] st, int ncat, float band,
                                 double vmin, double vmax, boolean horiz, List<Object[]> labels) {
        boolean stacked = "stacked".equals(g.grouping) || "percentStacked".equals(g.grouping);
        int nser = stacked ? 1 : Math.max(1, g.series.size());
        float gap = Math.max(0, Math.min(500, g.gapWidth)) / 100f;
        float overlap = stacked ? 1f : Math.max(-100, Math.min(100, g.overlap)) / 100f;
        float groupW = band / (1 + gap);
        float barW = nser > 1 ? groupW / (nser - (nser - 1) * overlap) : groupW;
        for (int si = 0; si < g.series.size(); si++) {
            ChartEngine.Series s = g.series.get(si);
            for (int i = 0; i < ncat; i++) {
                Double v = i < s.values.size() ? s.values.get(i) : null;
                if (v == null) continue;
                double a = st[si][i][0], b = st[si][i][1];
                int slot = stacked ? 0 : si;
                float off = (band - groupW) / 2 + slot * barW * (1 - overlap);
                RectF rect;
                if (horiz) {
                    float y = plot.bottom - band * (i + 1) + off;
                    float x1 = vpos(Math.min(a, b), vmin, vmax, plot, true), x2 = vpos(Math.max(a, b), vmin, vmax, plot, true);
                    rect = new RectF(x1, y, Math.max(x2, x1 + 0.5f), y + barW);
                } else {
                    float x = plot.left + band * i + off;
                    float y1 = vpos(Math.max(a, b), vmin, vmax, plot, false), y2 = vpos(Math.min(a, b), vmin, vmax, plot, false);
                    rect = new RectF(x, y1, x + barW, Math.max(y2, y1 + 0.5f));
                }
                Integer pc = s.pointColors.get(i);
                c.drawRect(rect, fill(pc != null ? pc : s.color));
                if (s.showValue) {
                    String t = ChartEngine.formatNumber(v, -1, false, true);
                    if (stacked) labels.add(new Object[]{rect.centerX(), rect.centerY(), t, true});
                    else if (horiz) labels.add(new Object[]{v >= 0 ? rect.right : rect.left, rect.centerY(), t, false});
                    else labels.add(new Object[]{rect.centerX(), v >= 0 ? rect.top : rect.bottom + 14f, t, false});
                }
            }
        }
    }

    private static void drawArea(Canvas c, RectF plot, ChartEngine.Group g, double[][][] st, int ncat, float band,
                                 double vmin, double vmax) {
        for (int si = 0; si < g.series.size(); si++) {
            ChartEngine.Series s = g.series.get(si);
            Path path = new Path();
            for (int i = 0; i < ncat; i++) {
                float x = plot.left + band * (i + 0.5f), y = vpos(st[si][i][1], vmin, vmax, plot, false);
                if (i == 0) path.moveTo(x, y);
                else path.lineTo(x, y);
            }
            for (int i = ncat - 1; i >= 0; i--) {
                path.lineTo(plot.left + band * (i + 0.5f), vpos(st[si][i][0], vmin, vmax, plot, false));
            }
            path.close();
            int col = s.color;
            if ("standard".equals(g.grouping) && g.series.size() > 1) col = (col & 0x00FFFFFF) | 0xC8000000;
            c.drawPath(path, fill(col));
        }
    }

    private static void drawLines(Canvas c, RectF plot, ChartEngine.Group g, double[][][] st, int ncat, float band,
                                  double vmin, double vmax, float density, List<Object[]> labels) {
        float w = Math.max(1.5f * density, Math.min(plot.width(), plot.height()) / 140f);
        for (int si = 0; si < g.series.size(); si++) {
            ChartEngine.Series s = g.series.get(si);
            Path path = new Path();
            boolean started = false;
            List<float[]> pts = new ArrayList<float[]>();
            for (int i = 0; i < ncat; i++) {
                Double v = i < s.values.size() ? s.values.get(i) : null;
                if (v == null) {
                    started = false;
                    continue;
                }
                float x = plot.left + band * (i + 0.5f), y = vpos(st[si][i][1], vmin, vmax, plot, false);
                pts.add(new float[]{x, y});
                if (s.showValue) labels.add(new Object[]{x, y, ChartEngine.formatNumber(v, -1, false, true), false});
                if (!started) {
                    path.moveTo(x, y);
                    started = true;
                } else path.lineTo(x, y);
            }
            c.drawPath(path, stroke(s.color, w));
            if (s.marker && ncat <= 40) for (float[] p : pts) c.drawCircle(p[0], p[1], w * 1.6f, fill(s.color));
        }
    }

    // ==================== Slayt görünümü ====================

    /** Slaytı dosyadaki gibi (şekiller kendi konumunda) çizen görünüm. */
    public static final class SlideView extends View {
        private OfficeEngines.SlideItem slide;
        private int number = 1;
        private boolean dark;
        private final Map<String, Bitmap> bitmaps = new HashMap<String, Bitmap>();

        public SlideView(Context ctx) {
            super(ctx);
        }

        public void setSlide(OfficeEngines.SlideItem s, int num, boolean darkMode) {
            slide = s;
            number = num;
            dark = darkMode;
            requestLayout();
            invalidate();
        }

        private double aspect() {
            return slide != null && !slide.shapes.isEmpty() ? slide.aspect : 16.0 / 9.0;
        }

        @Override
        protected void onMeasure(int widthSpec, int heightSpec) {
            int w = MeasureSpec.getSize(widthSpec);
            setMeasuredDimension(w, (int) (w / aspect()));
        }

        private Bitmap bitmap(String path, int maxW) {
            Bitmap b = bitmaps.get(path);
            if (b == null) {
                BitmapFactory.Options o = new BitmapFactory.Options();
                o.inJustDecodeBounds = true;
                BitmapFactory.decodeFile(path, o);
                int sample = 1;
                while (o.outWidth / (sample * 2) >= Math.max(maxW, 64)) sample *= 2;
                o = new BitmapFactory.Options();
                o.inSampleSize = sample;
                b = BitmapFactory.decodeFile(path, o);
                if (b != null) {
                    if (bitmaps.size() > 40) bitmaps.clear();
                    bitmaps.put(path, b);
                }
            }
            return b;
        }

        @Override
        protected void onDraw(Canvas c) {
            if (slide == null) return;
            RectF r = new RectF(0, 0, getWidth(), getHeight());
            float d = getResources().getDisplayMetrics().density;
            if (slide.shapes.isEmpty()) {
                drawSimple(c, r, d);
            } else {
                c.drawRect(r, fill(slide.bgColor));
                drawShapes(c, r, d);
            }
            c.drawRect(r, stroke(dark ? 0xFF334155 : 0xFFCBD5E1, d));
        }

        private void drawSimple(Canvas c, RectF r, float d) {
            c.drawRect(r, fill(0xFF0F172A));
            c.drawRect(r.left, r.top, r.right, r.top + r.height() * 0.025f, fill(0xFF38BDF8));
            float pad = r.width() * 0.06f;
            TextPaint tp = text(0xFF38BDF8, r.height() * 0.085f, true);
            String title = slide.title.isEmpty() ? "(Başlıksız Slayt)" : slide.title;
            layout(c, title, tp, r.left + pad, r.top + r.height() * 0.1f, r.width() - 2 * pad, Layout.Alignment.ALIGN_NORMAL);
            TextPaint bp = text(0xFFF8FAFC, r.height() * 0.05f, false);
            layout(c, slide.body, bp, r.left + pad, r.top + r.height() * 0.3f, r.width() - 2 * pad, Layout.Alignment.ALIGN_NORMAL);
            TextPaint np = text(0xFF94A3B8, r.height() * 0.04f, false);
            String n = String.valueOf(number);
            c.drawText(n, r.right - pad - np.measureText(n), r.bottom - r.height() * 0.05f, np);
        }

        private float layout(Canvas c, String s, TextPaint p, float x, float y, float w, Layout.Alignment al) {
            @SuppressWarnings("deprecation")
            StaticLayout sl = new StaticLayout(s == null ? "" : s, p, Math.max(1, (int) w), al, 1.0f, 0f, false);
            c.save();
            c.translate(x, y);
            sl.draw(c);
            c.restore();
            return sl.getHeight();
        }

        private void drawShapes(Canvas c, RectF r, float d) {
            float pxPerPt = (float) (r.height() / Math.max(slide.slideHpt, 1));
            int defaultText = 0xFF0F172A;
            int lum = (int) (0.299 * Color.red(slide.bgColor) + 0.587 * Color.green(slide.bgColor)
                    + 0.114 * Color.blue(slide.bgColor));
            if (lum < 128) defaultText = 0xFFF8FAFC;
            boolean edited = slide.edited();
            boolean bodyDrawn = false;
            for (OfficeEngines.SlideShape sh : slide.shapes) {
                RectF b = new RectF((float) (r.left + sh.x * r.width()), (float) (r.top + sh.y * r.height()),
                        (float) (r.left + (sh.x + sh.w) * r.width()), (float) (r.top + (sh.y + sh.h) * r.height()));
                c.save();
                if (sh.rotation != 0) c.rotate((float) sh.rotation, b.centerX(), b.centerY());
                if ("picture".equals(sh.kind)) {
                    Bitmap bm = bitmap(sh.imagePath, (int) b.width());
                    if (bm != null) c.drawBitmap(bm, null, b, new Paint(Paint.FILTER_BITMAP_FLAG));
                } else if ("chart".equals(sh.kind) && sh.chart != null) {
                    drawChart(c, b, sh.chart, false, d * 0.55f);
                } else if ("table".equals(sh.kind)) {
                    drawTable(c, b, sh, pxPerPt, defaultText);
                } else {
                    if (sh.fill != 0 || sh.line != 0) {
                        if (sh.fill != 0) shapeGeom(c, b, sh.geom, fill(sh.fill), d);
                        if (sh.line != 0) shapeGeom(c, b, sh.geom, stroke(sh.line, d), d);
                    }
                    List<OfficeEngines.SlidePara> paras = sh.paras;
                    if (edited && "title".equals(sh.role)) paras = replaceText(sh.paras, slide.title);
                    else if (edited && sh.role.startsWith("body")) {
                        paras = bodyDrawn ? new ArrayList<OfficeEngines.SlidePara>() : replaceText(sh.paras, slide.body);
                        bodyDrawn = true;
                    }
                    drawParas(c, b, paras, sh.anchor, pxPerPt, defaultText);
                }
                c.restore();
            }
        }

        private List<OfficeEngines.SlidePara> replaceText(List<OfficeEngines.SlidePara> styles, String text) {
            List<OfficeEngines.SlidePara> out = new ArrayList<OfficeEngines.SlidePara>();
            String[] lines = (text == null ? "" : text).split("\n", -1);
            for (int i = 0; i < lines.length; i++) {
                OfficeEngines.SlidePara st = styles.isEmpty() ? new OfficeEngines.SlidePara()
                        : styles.get(Math.min(i, styles.size() - 1));
                OfficeEngines.SlidePara p = new OfficeEngines.SlidePara();
                p.text = lines[i];
                p.sizePt = st.sizePt;
                p.bold = st.bold;
                p.italic = st.italic;
                p.color = st.color;
                p.align = st.align;
                p.level = st.level;
                p.bullet = st.bullet;
                out.add(p);
            }
            return out;
        }

        private void shapeGeom(Canvas c, RectF b, String geom, Paint p, float d) {
            if ("ellipse".equals(geom)) c.drawOval(b, p);
            else if (geom != null && geom.startsWith("round")) {
                float rad = Math.min(b.width(), b.height()) * 0.16f;
                c.drawRoundRect(b, rad, rad, p);
            } else if ("line".equals(geom) || "straightConnector1".equals(geom)) c.drawLine(b.left, b.top, b.right, b.bottom, p);
            else c.drawRect(b, p);
        }

        private void drawParas(Canvas c, RectF b, List<OfficeEngines.SlidePara> paras, String anchor, float pxPerPt,
                               int defaultText) {
            float insetX = 7.2f * pxPerPt, insetY = 3.6f * pxPerPt;
            float w = Math.max(1, b.width() - 2 * insetX);
            List<StaticLayout> layouts = new ArrayList<StaticLayout>();
            List<Float> indents = new ArrayList<Float>();
            float total = 0;
            for (OfficeEngines.SlidePara p : paras) {
                TextPaint tp = text(p.color != 0 ? p.color : defaultText, (float) Math.max(1, p.sizePt * pxPerPt), p.bold);
                if (p.italic) tp.setTextSkewX(-0.2f);
                float indent = (float) ((p.level * 0.5 + (p.bullet ? 0.3 : 0)) * 72 * pxPerPt);
                Layout.Alignment al = "ctr".equals(p.align) ? Layout.Alignment.ALIGN_CENTER
                        : "r".equals(p.align) ? Layout.Alignment.ALIGN_OPPOSITE : Layout.Alignment.ALIGN_NORMAL;
                String s = (p.bullet && !p.text.isEmpty() ? "• " : "") + p.text;
                @SuppressWarnings("deprecation")
                StaticLayout sl = new StaticLayout(s, tp, (int) Math.max(1, w - indent), al, 1.0f, 0f, false);
                layouts.add(sl);
                indents.add(indent);
                total += sl.getHeight() + tp.getTextSize() * 0.15f;
            }
            float y = b.top + insetY;
            if ("ctr".equals(anchor)) y = b.top + (b.height() - total) / 2;
            else if ("b".equals(anchor)) y = b.bottom - insetY - total;
            for (int i = 0; i < layouts.size(); i++) {
                StaticLayout sl = layouts.get(i);
                c.save();
                c.translate(b.left + insetX + indents.get(i), y);
                sl.draw(c);
                c.restore();
                y += sl.getHeight() + sl.getPaint().getTextSize() * 0.15f;
            }
        }

        private void drawTable(Canvas c, RectF b, OfficeEngines.SlideShape sh, float pxPerPt, int fg) {
            int rows = sh.table.size();
            if (rows == 0) return;
            int cols = 1;
            for (List<String> row : sh.table) cols = Math.max(cols, row.size());
            float rh = b.height() / rows, cw = b.width() / cols;
            float size = Math.max(6, Math.min(14 * pxPerPt, rh * 0.45f));
            for (int i = 0; i < rows; i++) {
                for (int j = 0; j < cols; j++) {
                    RectF cell = new RectF(b.left + j * cw, b.top + i * rh, b.left + (j + 1) * cw, b.top + (i + 1) * rh);
                    if (i == 0) c.drawRect(cell, fill(0xFF2563EB));
                    else if (i % 2 == 0) c.drawRect(cell, fill(0x1A2563EB));
                    c.drawRect(cell, stroke(0xFFCBD5E1, 1));
                    String t = j < sh.table.get(i).size() ? sh.table.get(i).get(j) : "";
                    TextPaint tp = text(i == 0 ? Color.WHITE : fg, size, i == 0);
                    c.drawText(ellipsize(t, tp, cw - 8), cell.left + 4, cell.centerY() + size * 0.35f, tp);
                }
            }
        }
    }
}
