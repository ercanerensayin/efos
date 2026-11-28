package org.efosofis.mobile;

import android.app.Activity;
import android.content.ClipData;
import android.content.Intent;
import android.database.Cursor;
import android.graphics.Color;
import android.graphics.Typeface;
import android.graphics.drawable.GradientDrawable;
import android.net.Uri;
import android.os.Bundle;
import android.provider.OpenableColumns;
import android.text.TextUtils;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.WindowInsets;
import android.widget.Button;
import android.widget.EditText;
import android.widget.FrameLayout;
import android.widget.HorizontalScrollView;
import android.widget.ImageButton;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.ScrollView;
import android.widget.TextView;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * EFOS-Ofis Android — Belge (.docx), Tablo (.xlsx/.csv + Formül), Sunu (.pptx),
 * PDF Okuyucu/Oluşturucu ve Güvenli ZIP.
 *
 * <p>Dosya işlemleri arka plan iş parçacığında yapılır (arayüz donmaz). Telefondan açılan
 * dosyalar kaydedilince asıl konumlarına da yazılır; "Telefona Kaydet" ve "Paylaş" ile
 * belgeler çalışma klasörünün dışına çıkarılabilir.</p>
 */
public class MainActivity extends Activity {

    static final String APP_VERSION = "2.3";

    private static final int REQ_OPEN_DOCUMENT = 1001;
    private static final int REQ_EXPORT_DOCUMENT = 1002;
    private static final int MIN_ROWS = 12;
    private static final int MIN_COLS = 5;
    private static final int MAX_ROWS = 150;
    private static final int MAX_COLS = 12;

    private final ExecutorService io = Executors.newSingleThreadExecutor();

    private File workDir;
    private boolean darkMode = false;
    private int activeTab = 0;

    private LinearLayout rootLayout;
    private LinearLayout topBar;
    private FrameLayout contentContainer;
    private TextView statusBar;
    private LinearLayout navBar;

    // Telefondan (SAF) açılan dosyaların asıl adresleri: yerel kopya -> kaynak Uri
    private final Map<String, Uri> externalSources = new HashMap<String, Uri>();
    private File pendingExport;

    // Belge durumu
    private EditText docNameInput;
    private EditText docEditor;
    private File docSource;

    // Tablo durumu
    private EditText sheetNameInput;
    private TextView sheetFormulaBanner;
    private Button sheetCalcBtn;
    private LinearLayout sheetGrid;
    private final Map<String, String> sheetRawCells = new HashMap<String, String>();
    private EditText[][] sheetInputs = new EditText[0][0];
    private int sheetRows = MIN_ROWS;
    private int sheetCols = MIN_COLS;
    private boolean sheetShowEvaluated = false;
    private File sheetSource;

    // Sunu durumu
    private EditText slideNameInput;
    private TextView slideCounterLbl;
    private EditText slideTitleInput;
    private EditText slideBodyInput;
    private final List<OfficeEngines.SlideItem> slides = new ArrayList<OfficeEngines.SlideItem>();
    private int slideIndex = 0;
    private File slideSource;

    // PDF durumu
    private EditText pdfNameInput;
    private EditText pdfTextInput;
    private TextView pdfPageLbl;
    private ImageView pdfImageView;
    private int pdfPageIndex = 0;
    private int pdfTotalPages = 0;

    // ZIP durumu
    private EditText zipNameInput;
    private TextView zipLogView;

    private final View[] tabViews = new View[5];

    // ---- Material 3 tarzı renk paleti (kütüphanesiz) ----
    private static final class Pal {
        int bg, surface, container, containerHigh, onSurface, onVariant, outline, outlineVariant;
        int primary, onPrimary, primaryContainer, onPrimaryContainer, secondaryContainer, onSecondaryContainer;
        int error;
    }

    private static Pal palette(boolean dark) {
        Pal p = new Pal();
        if (!dark) {
            p.bg = 0xFFF7F9FC; p.surface = 0xFFFFFFFF; p.container = 0xFFEEF2F7; p.containerHigh = 0xFFE4E9F1;
            p.onSurface = 0xFF0F172A; p.onVariant = 0xFF475569; p.outline = 0xFF94A3B8; p.outlineVariant = 0xFFD5DCE6;
            p.primary = 0xFF2563EB; p.onPrimary = 0xFFFFFFFF; p.primaryContainer = 0xFFDBE6FF; p.onPrimaryContainer = 0xFF0B2A6B;
            p.secondaryContainer = 0xFFD8E2F6; p.onSecondaryContainer = 0xFF13233F; p.error = 0xFFB91C1C;
        } else {
            p.bg = 0xFF0B1220; p.surface = 0xFF111A2B; p.container = 0xFF162033; p.containerHigh = 0xFF1E293B;
            p.onSurface = 0xFFE2E8F0; p.onVariant = 0xFF94A3B8; p.outline = 0xFF64748B; p.outlineVariant = 0xFF2A3850;
            p.primary = 0xFF8AB4FF; p.onPrimary = 0xFF0A2557; p.primaryContainer = 0xFF1E3A8A; p.onPrimaryContainer = 0xFFDBE6FF;
            p.secondaryContainer = 0xFF2A3A57; p.onSecondaryContainer = 0xFFDCE4F5; p.error = 0xFFF87171;
        }
        return p;
    }

    private Pal pal = palette(false);
    private final List<Button> filledBtns = new ArrayList<Button>();
    private final List<Button> tonalBtns = new ArrayList<Button>();
    private final List<EditText> fields = new ArrayList<EditText>();
    private final List<View> cards = new ArrayList<View>();
    private final List<TextView> bodyTexts = new ArrayList<TextView>();
    private final List<TextView> mutedTexts = new ArrayList<TextView>();
    private final List<ImageView> navIcons = new ArrayList<ImageView>();
    private final List<View> navPills = new ArrayList<View>();
    private final List<TextView> navLabels = new ArrayList<TextView>();
    private ImageButton themeIconBtn;
    private ImageButton openIconBtn;
    private TextView appTitle;
    private TextView appSubtitle;

    // ---- Grafik ve slayt görünümleri ----
    private LinearLayout docChartStrip;
    private HorizontalScrollView docChartScroll;
    private LinearLayout sheetChartList;
    private OfficeEngines.ChartBundle sheetCharts;
    private ChartViews.SlideView slideView;
    private File slideImageDir;

    // ==================== Arka plan işleri ====================

    interface Job {
        Object run() throws Exception;
    }

    interface Done {
        void ok(Object result) throws Exception;
    }

    /** Dosya işini arka planda çalıştırır, sonucu arayüz iş parçacığında işler. */
    private void runIo(String busyMsg, final Job job, final Done done) {
        setStatus(busyMsg);
        io.execute(new Runnable() {
            @Override
            public void run() {
                Object result = null;
                Exception error = null;
                try {
                    result = job.run();
                } catch (Exception ex) {
                    error = ex;
                } catch (OutOfMemoryError oom) {
                    error = new Exception("Dosya bu cihaz için çok büyük (bellek yetersiz)");
                }
                final Object r = result;
                final Exception e = error;
                runOnUiThread(new Runnable() {
                    @Override
                    public void run() {
                        if (isFinishing()) return;
                        if (e != null) {
                            setStatus("Hata: " + (e.getMessage() != null ? e.getMessage() : e.getClass().getSimpleName()));
                            return;
                        }
                        try {
                            if (done != null) done.ok(r);
                        } catch (Exception ex) {
                            setStatus("Hata: " + ex.getMessage());
                        }
                    }
                });
            }
        });
    }

    @Override
    protected void onDestroy() {
        io.shutdown();
        super.onDestroy();
    }

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);

        File base = getExternalFilesDir(null);
        if (base == null) base = getFilesDir();
        workDir = new File(base, "EFOS-Ofis");
        workDir.mkdirs();

        initDefaultData();
        buildRootUi();
        // Android 15 (API 35) uygulamayı kenardan kenara çizer: içerik durum ve gezinme
        // çubuklarının altında kalmasın diye sistem boşlukları kadar iç kenar bırakılır.
        rootLayout.setOnApplyWindowInsetsListener(new View.OnApplyWindowInsetsListener() {
            @Override
            @SuppressWarnings("deprecation")
            public WindowInsets onApplyWindowInsets(View v, WindowInsets insets) {
                v.setPadding(insets.getSystemWindowInsetLeft(), insets.getSystemWindowInsetTop(),
                        insets.getSystemWindowInsetRight(), insets.getSystemWindowInsetBottom());
                return insets;
            }
        });
        setContentView(rootLayout);
        selectTab(0);
    }

    private void initDefaultData() {
        sheetRawCells.put("0:0", "Kalem");
        sheetRawCells.put("0:1", "Tutar");
        sheetRawCells.put("1:0", "Kira");
        sheetRawCells.put("1:1", "12.000");
        sheetRawCells.put("2:0", "Fatura");
        sheetRawCells.put("2:1", "3.000,50");
        sheetRawCells.put("3:0", "Toplam");
        sheetRawCells.put("3:1", "=TOPLA(B2:B3)");

        slides.add(new OfficeEngines.SlideItem(
                "EFOS-Ofis Mobil Sunu",
                "• 16:9 PowerPoint (.pptx) uyumlu\n• Masaüstü EFOS-Ofis ile uyumlu",
                ""
        ));
    }

    private File fileFrom(EditText nameInput, String fallback) {
        String name = nameInput.getText().toString().trim();
        if (name.isEmpty()) name = fallback;
        // Yol ayırıcıları ile çalışma klasörü dışına çıkılmasın
        name = name.replace('/', '_').replace('\\', '_');
        return new File(workDir, name);
    }

    private static String lower(String s) {
        return s.toLowerCase(Locale.ROOT);
    }

    /** Kaydedilen dosya telefondan açıldıysa asıl konumuna da yazar. Mesaj eki döndürür. */
    private String writeBackIfExternal(File f) {
        Uri uri = externalSources.get(f.getAbsolutePath());
        if (uri == null) return "";
        try {
            copyFileToUri(f, uri);
            return " • telefondaki asıl dosya da güncellendi";
        } catch (Exception ex) {
            return " • asıl dosyaya yazılamadı (" + ex.getMessage() + "), \"Telefona Kaydet\" ile aktarın";
        }
    }

    private void copyFileToUri(File f, Uri uri) throws Exception {
        try (InputStream in = new FileInputStream(f);
             OutputStream out = getContentResolver().openOutputStream(uri, "wt")) {
            if (out == null) throw new IllegalStateException("yazma izni yok");
            byte[] buf = new byte[16384];
            int n;
            while ((n = in.read(buf)) >= 0) out.write(buf, 0, n);
        }
    }

    private int dp(int value) {
        return (int) TypedValue.applyDimension(
                TypedValue.COMPLEX_UNIT_DIP, value, getResources().getDisplayMetrics()
        );
    }

    private GradientDrawable cardBg(int bgColor, int strokeColor, int radiusDp) {
        GradientDrawable gd = new GradientDrawable();
        gd.setColor(bgColor);
        gd.setCornerRadius(dp(radiusDp));
        if (strokeColor != 0) gd.setStroke(dp(1), strokeColor);
        return gd;
    }

    /** Material 3 düğme: primary=dolgulu, değilse tonlu (hap biçimli). */
    private Button makeBtn(String text, boolean primary, View.OnClickListener listener) {
        Button b = new Button(this);
        b.setText(text);
        b.setAllCaps(false);
        b.setTextSize(13.5f);
        b.setTypeface(Typeface.create("sans-serif-medium", Typeface.NORMAL));
        b.setPadding(dp(14), dp(8), dp(14), dp(8));
        b.setMinHeight(dp(44));
        b.setMinimumHeight(dp(44));
        b.setStateListAnimator(null);
        b.setElevation(0f);
        (primary ? filledBtns : tonalBtns).add(b);
        styleBtn(b, primary);
        b.setOnClickListener(listener);
        return b;
    }

    private void styleBtn(Button b, boolean primary) {
        if (primary) {
            b.setBackground(cardBg(pal.primary, 0, 22));
            b.setTextColor(pal.onPrimary);
        } else {
            b.setBackground(cardBg(pal.secondaryContainer, 0, 22));
            b.setTextColor(pal.onSecondaryContainer);
        }
    }

    private EditText makeField(String initial, String hint, boolean multiline) {
        EditText et = new EditText(this);
        et.setText(initial);
        et.setHint(hint);
        et.setTextSize(15f);
        et.setPadding(dp(14), dp(11), dp(14), dp(11));
        fields.add(et);
        styleField(et);
        if (multiline) {
            et.setSingleLine(false);
            et.setGravity(Gravity.TOP | Gravity.START);
            et.setLineSpacing(dp(2), 1f);
        } else {
            et.setSingleLine(true);
        }
        return et;
    }

    private void styleField(EditText et) {
        et.setBackground(cardBg(pal.surface, pal.outlineVariant, 12));
        et.setTextColor(pal.onSurface);
        et.setHintTextColor(pal.onVariant);
    }

    private TextView sectionLabel(String text) {
        TextView tv = new TextView(this);
        tv.setText(text);
        tv.setTextSize(13f);
        tv.setTypeface(Typeface.create("sans-serif-medium", Typeface.NORMAL));
        tv.setPadding(dp(4), dp(10), dp(4), dp(6));
        tv.setTextColor(pal.onVariant);
        mutedTexts.add(tv);
        return tv;
    }

    private ImageButton iconBtn(int drawableRes, String desc, View.OnClickListener l) {
        ImageButton b = new ImageButton(this);
        b.setImageResource(drawableRes);
        b.setContentDescription(desc);
        b.setBackground(cardBg(0x00000000, 0, 20));
        b.setPadding(dp(10), dp(10), dp(10), dp(10));
        b.setScaleType(ImageView.ScaleType.FIT_CENTER);
        b.setOnClickListener(l);
        return b;
    }

    private LinearLayout.LayoutParams weightLp(float weight, int height) {
        LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(0, height, weight);
        lp.setMargins(dp(3), dp(2), dp(3), dp(2));
        return lp;
    }

    private void setStatus(String msg) {
        if (statusBar != null) statusBar.setText(msg);
    }

    private void buildRootUi() {
        rootLayout = new LinearLayout(this);
        rootLayout.setOrientation(LinearLayout.VERTICAL);

        // Üst uygulama çubuğu (Material 3: yüzey rengi, başlık + simge eylemler)
        topBar = new LinearLayout(this);
        topBar.setOrientation(LinearLayout.HORIZONTAL);
        topBar.setPadding(dp(18), dp(10), dp(6), dp(8));
        topBar.setGravity(Gravity.CENTER_VERTICAL);

        LinearLayout titleBox = new LinearLayout(this);
        titleBox.setOrientation(LinearLayout.VERTICAL);
        appTitle = new TextView(this);
        appTitle.setText("EFOS-Ofis");
        appTitle.setTextSize(22f);
        appTitle.setTypeface(Typeface.create("sans-serif", Typeface.NORMAL));
        appSubtitle = new TextView(this);
        appSubtitle.setText("Belge • Tablo • Sunu • PDF • ZIP  ·  v" + APP_VERSION);
        appSubtitle.setTextSize(12f);
        titleBox.addView(appTitle);
        titleBox.addView(appSubtitle);
        topBar.addView(titleBox, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));

        openIconBtn = iconBtn(R.drawable.ic_folder_open, "Telefondan dosya aç", new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                launchSystemFilePicker();
            }
        });
        topBar.addView(openIconBtn, new LinearLayout.LayoutParams(dp(46), dp(46)));
        themeIconBtn = iconBtn(R.drawable.ic_moon, "Koyu / açık tema", new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                darkMode = !darkMode;
                applyThemeColors();
            }
        });
        topBar.addView(themeIconBtn, new LinearLayout.LayoutParams(dp(46), dp(46)));
        rootLayout.addView(topBar);

        // İçerik alanı
        contentContainer = new FrameLayout(this);
        contentContainer.setPadding(dp(14), dp(4), dp(14), dp(6));
        tabViews[0] = buildDocTab();
        tabViews[1] = buildSheetTab();
        tabViews[2] = buildSlideTab();
        tabViews[3] = buildPdfTab();
        tabViews[4] = buildZipTab();
        for (View v : tabViews) {
            v.setVisibility(View.GONE);
            contentContainer.addView(v, new FrameLayout.LayoutParams(
                    ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
        }
        rootLayout.addView(contentContainer, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));

        // Durum satırı
        statusBar = new TextView(this);
        statusBar.setText("EFOS-Ofis hazır • Belgeler: " + workDir.getName());
        statusBar.setTextSize(12f);
        statusBar.setSingleLine(true);
        statusBar.setEllipsize(TextUtils.TruncateAt.END);
        statusBar.setPadding(dp(18), dp(6), dp(18), dp(6));
        rootLayout.addView(statusBar);

        // Material 3 gezinme çubuğu: simge hap göstergesi + etiket
        navBar = new LinearLayout(this);
        navBar.setOrientation(LinearLayout.HORIZONTAL);
        navBar.setPadding(dp(4), dp(10), dp(4), dp(12));
        String[] labels = new String[]{"Belge", "Tablo", "Sunu", "PDF", "ZIP"};
        int[] icons = new int[]{R.drawable.ic_file_text, R.drawable.ic_sheet, R.drawable.ic_presentation,
                R.drawable.ic_book_open, R.drawable.ic_file_archive};
        for (int i = 0; i < labels.length; i++) {
            final int idx = i;
            LinearLayout item = new LinearLayout(this);
            item.setOrientation(LinearLayout.VERTICAL);
            item.setGravity(Gravity.CENTER_HORIZONTAL);
            item.setClickable(true);
            item.setOnClickListener(new View.OnClickListener() {
                @Override
                public void onClick(View v) {
                    selectTab(idx);
                }
            });
            FrameLayout pill = new FrameLayout(this);
            ImageView ic = new ImageView(this);
            ic.setImageResource(icons[i]);
            FrameLayout.LayoutParams icLp = new FrameLayout.LayoutParams(dp(22), dp(22), Gravity.CENTER);
            pill.addView(ic, icLp);
            item.addView(pill, new LinearLayout.LayoutParams(dp(60), dp(32)));
            TextView lbl = new TextView(this);
            lbl.setText(labels[i]);
            lbl.setTextSize(12f);
            lbl.setGravity(Gravity.CENTER);
            lbl.setPadding(0, dp(4), 0, 0);
            item.addView(lbl);
            navIcons.add(ic);
            navPills.add(pill);
            navLabels.add(lbl);
            navBar.addView(item, new LinearLayout.LayoutParams(0, ViewGroup.LayoutParams.WRAP_CONTENT, 1f));
        }
        rootLayout.addView(navBar);
        applyThemeColors();
    }

    private void applyThemeColors() {
        pal = palette(darkMode);
        rootLayout.setBackgroundColor(pal.bg);
        topBar.setBackgroundColor(pal.bg);
        appTitle.setTextColor(pal.onSurface);
        appSubtitle.setTextColor(pal.onVariant);
        themeIconBtn.setImageResource(darkMode ? R.drawable.ic_sun : R.drawable.ic_moon);
        themeIconBtn.setColorFilter(pal.onVariant);
        openIconBtn.setColorFilter(pal.onVariant);
        statusBar.setBackgroundColor(pal.bg);
        statusBar.setTextColor(pal.onVariant);
        navBar.setBackgroundColor(pal.container);
        for (Button b : filledBtns) styleBtn(b, true);
        for (Button b : tonalBtns) styleBtn(b, false);
        for (EditText et : fields) styleField(et);
        for (View v : cards) v.setBackground(cardBg(pal.surface, pal.outlineVariant, 16));
        for (TextView t : bodyTexts) t.setTextColor(pal.onSurface);
        for (TextView t : mutedTexts) t.setTextColor(pal.onVariant);
        if (sheetFormulaBanner != null) {
            sheetFormulaBanner.setBackground(cardBg(pal.primaryContainer, 0, 12));
            sheetFormulaBanner.setTextColor(pal.onPrimaryContainer);
        }
        if (sheetInputs != null && sheetGrid != null) rebuildSheetGridColors();
        refreshChartViews();
        if (slideView != null && !slides.isEmpty()) slideView.setSlide(slides.get(slideIndex), slideIndex + 1, darkMode);
        selectTab(activeTab);
    }

    private void selectTab(int index) {
        activeTab = index;
        for (int i = 0; i < tabViews.length; i++) {
            tabViews[i].setVisibility(i == index ? View.VISIBLE : View.GONE);
            boolean on = i == index;
            navPills.get(i).setBackground(cardBg(on ? pal.secondaryContainer : 0x00000000, 0, 16));
            navIcons.get(i).setColorFilter(on ? pal.onSecondaryContainer : pal.onVariant);
            navLabels.get(i).setTextColor(on ? pal.onSurface : pal.onVariant);
            navLabels.get(i).setTypeface(Typeface.create("sans-serif-medium", on ? Typeface.BOLD : Typeface.NORMAL));
        }
    }

    // ==================== Dışa aktarma ve paylaşma ====================

    private LinearLayout exportRow(final EditText nameInput, final String fallback) {
        LinearLayout row = new LinearLayout(this);
        row.setOrientation(LinearLayout.HORIZONTAL);
        row.setPadding(0, 0, 0, dp(6));
        row.addView(makeBtn("Telefona Kaydet…", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                exportToDevice(fileFrom(nameInput, fallback));
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        row.addView(makeBtn("Paylaş", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                shareFile(fileFrom(nameInput, fallback));
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        return row;
    }

    /** Sistem "Farklı Kaydet" ekranıyla dosyayı İndirilenler, Drive vb. konuma kopyalar. */
    private void exportToDevice(File f) {
        if (!f.isFile()) {
            setStatus("Önce kaydedin: " + f.getName() + " bulunamadı");
            return;
        }
        pendingExport = f;
        Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
        intent.addCategory(Intent.CATEGORY_OPENABLE);
        intent.setType(EfosFileProvider.mimeFor(f.getName()));
        intent.putExtra(Intent.EXTRA_TITLE, f.getName());
        startActivityForResult(intent, REQ_EXPORT_DOCUMENT);
    }

    private void shareFile(File f) {
        if (!f.isFile()) {
            setStatus("Önce kaydedin: " + f.getName() + " bulunamadı");
            return;
        }
        Uri uri = EfosFileProvider.uriFor(f);
        Intent send = new Intent(Intent.ACTION_SEND);
        send.setType(EfosFileProvider.mimeFor(f.getName()));
        send.putExtra(Intent.EXTRA_STREAM, uri);
        send.putExtra(Intent.EXTRA_SUBJECT, f.getName());
        send.setClipData(ClipData.newRawUri(f.getName(), uri));
        send.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        startActivity(Intent.createChooser(send, f.getName() + " paylaş"));
    }

    // ==================== 1. BELGE SEKMESİ (.docx / .md / PDF) ====================

    private View buildDocTab() {
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);

        docNameInput = makeField("belge.docx", "Dosya adı (.docx / .md / .txt)", false);
        col.addView(docNameInput, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));

        LinearLayout actions = new LinearLayout(this);
        actions.setOrientation(LinearLayout.HORIZONTAL);
        actions.setPadding(0, dp(6), 0, dp(6));
        actions.addView(makeBtn("Aç", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                openDocFromWorkDir();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        actions.addView(makeBtn("Kaydet", true, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                saveDocToWorkDir();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        actions.addView(makeBtn("PDF Yap", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                exportDocToPdf();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(actions);
        col.addView(exportRow(docNameInput, "belge.docx"));

        docEditor = makeField(
                "EFOS-Ofis Mobil Belge\n\nWord (.docx) belgenizi yazıp kaydedebilir veya tek dokunuşla PDF oluşturabilirsiniz.\n"
                        + "Telefondan açtığınız belgelerin biçimi (yazı tipi, başlık, liste, resim, üstbilgi) kaydederken korunur.",
                "Belge içeriğinizi buraya yazın...",
                true
        );
        col.addView(docEditor, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));

        // Belgedeki grafikler (salt okunur; kayıtta dosyada aynen korunur)
        docChartScroll = new HorizontalScrollView(this);
        docChartScroll.setHorizontalScrollBarEnabled(false);
        docChartStrip = new LinearLayout(this);
        docChartStrip.setOrientation(LinearLayout.HORIZONTAL);
        docChartStrip.setPadding(0, dp(8), 0, dp(2));
        docChartScroll.addView(docChartStrip);
        docChartScroll.setVisibility(View.GONE);
        col.addView(docChartScroll);
        return col;
    }

    // ==================== Grafik kartları ====================

    private View chartCard(ChartEngine.Model m, int widthPx) {
        LinearLayout card = new LinearLayout(this);
        card.setOrientation(LinearLayout.VERTICAL);
        card.setPadding(dp(8), dp(8), dp(8), dp(6));
        card.setBackground(cardBg(pal.surface, pal.outlineVariant, 16));
        ChartViews.ChartView cv = new ChartViews.ChartView(this);
        cv.setModel(m, darkMode);
        card.addView(cv, new LinearLayout.LayoutParams(widthPx, ViewGroup.LayoutParams.WRAP_CONTENT));
        TextView cap = new TextView(this);
        cap.setText((m.title.isEmpty() ? "Grafik" : m.title) + " · " + m.typeLabel());
        cap.setTextSize(11.5f);
        cap.setSingleLine(true);
        cap.setEllipsize(TextUtils.TruncateAt.END);
        cap.setPadding(dp(4), dp(4), dp(4), 0);
        cap.setTextColor(pal.onVariant);
        card.addView(cap, new LinearLayout.LayoutParams(widthPx, ViewGroup.LayoutParams.WRAP_CONTENT));
        return card;
    }

    private OfficeEngines.ChartBundle docCharts;

    private void showDocCharts(OfficeEngines.ChartBundle bundle) {
        docCharts = bundle;
        docChartStrip.removeAllViews();
        if (bundle == null || bundle.xmls.isEmpty()) {
            docChartScroll.setVisibility(View.GONE);
            return;
        }
        int w = (int) (getResources().getDisplayMetrics().widthPixels * 0.78f);
        for (byte[] xml : bundle.xmls) {
            View card = chartCard(ChartEngine.parse(xml, bundle.accents, null), w);
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(
                    ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
            lp.rightMargin = dp(10);
            docChartStrip.addView(card, lp);
        }
        docChartScroll.setVisibility(View.VISIBLE);
    }

    /** Tablodaki (formüller hesaplanmış) değerlerle grafik çözümleyicisi. */
    private ChartEngine.Resolver sheetResolver() {
        final Map<String, String> snapshot = new HashMap<String, String>(sheetRawCells);
        final FormulaEngine engine = new FormulaEngine(new FormulaEngine.CellProvider() {
            @Override
            public String getRawCell(int row, int col) {
                String v = snapshot.get(FormulaEngine.cellKey(row, col));
                return v != null ? v : "";
            }
        });
        final String sheetName = sheetCharts == null ? "" : sheetCharts.sheetName;
        return new ChartEngine.Resolver() {
            @Override
            public List<String> resolve(String ref) {
                Object[] p = ChartEngine.parseRef(ref);
                if (p == null || !((String) p[0]).equalsIgnoreCase(sheetName)) return null;
                int r1 = (Integer) p[1], c1 = (Integer) p[2], r2 = (Integer) p[3], c2 = (Integer) p[4];
                if ((long) (r2 - r1 + 1) * (c2 - c1 + 1) > 5000) return null;
                List<String> out = new ArrayList<String>();
                for (int r = r1; r <= r2; r++) {
                    for (int c = c1; c <= c2; c++) {
                        String raw = snapshot.get(FormulaEngine.cellKey(r, c));
                        if (raw == null || raw.isEmpty()) {
                            out.add(null);
                        } else if (raw.startsWith("=")) {
                            Object v = engine.evaluateCell(r, c);
                            out.add(v instanceof Number ? String.valueOf(((Number) v).doubleValue())
                                    : FormulaEngine.formatDisplayValue(v));
                        } else {
                            Object lit = FormulaEngine.literalValue(raw);
                            out.add(lit instanceof Number ? String.valueOf(((Number) lit).doubleValue())
                                    : (raw.startsWith("'") ? raw.substring(1) : raw));
                        }
                    }
                }
                return out;
            }

            @Override
            public boolean prefer() {
                return true;
            }
        };
    }

    private void showSheetCharts() {
        if (sheetChartList == null) return;
        sheetChartList.removeAllViews();
        if (sheetCharts == null || sheetCharts.xmls.isEmpty()) {
            sheetChartList.setVisibility(View.GONE);
            return;
        }
        sheetChartList.setVisibility(View.VISIBLE);
        TextView head = sectionLabel("Bu sayfadaki grafikler (" + sheetCharts.xmls.size()
                + ") — dosyada korunur, Hesapla ile güncellenir");
        mutedTexts.remove(head);
        sheetChartList.addView(head);
        ChartEngine.Resolver res = sheetResolver();
        int w = getResources().getDisplayMetrics().widthPixels - dp(48);
        for (byte[] xml : sheetCharts.xmls) {
            View card = chartCard(ChartEngine.parse(xml, sheetCharts.accents, res), w);
            LinearLayout.LayoutParams lp = new LinearLayout.LayoutParams(
                    ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
            lp.bottomMargin = dp(10);
            sheetChartList.addView(card, lp);
        }
    }

    private void refreshChartViews() {
        if (docChartStrip != null && docCharts != null) showDocCharts(docCharts);
        if (sheetChartList != null && sheetCharts != null) showSheetCharts();
    }

    private void openDocFromWorkDir() {
        final File f = fileFrom(docNameInput, "belge.docx");
        if (!f.isFile()) {
            setStatus("Dosya bulunamadı: " + f.getName());
            return;
        }
        runIo("Açılıyor: " + f.getName() + "…", new Job() {
            @Override
            public Object run() throws Exception {
                boolean docx = lower(f.getName()).endsWith(".docx");
                String text = docx ? OfficeEngines.readDocx(f) : OfficeEngines.readUtf8(f);
                return new Object[]{text, docx ? OfficeEngines.docxCharts(f) : null};
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                Object[] r = (Object[]) result;
                docEditor.setText((String) r[0]);
                docSource = lower(f.getName()).endsWith(".docx") ? f : null;
                OfficeEngines.ChartBundle b = (OfficeEngines.ChartBundle) r[1];
                showDocCharts(b);
                int n = b == null ? 0 : b.xmls.size();
                setStatus("Belge açıldı: " + f.getName() + (n > 0 ? " • " + n + " grafik (kaydederken korunur)" : ""));
            }
        });
    }

    private void saveDocToWorkDir() {
        String name = docNameInput.getText().toString().trim();
        if (name.isEmpty()) name = "belge.docx";
        if (!name.contains(".")) name += ".docx";
        docNameInput.setText(name);
        final File f = fileFrom(docNameInput, "belge.docx");
        final String txt = docEditor.getText().toString();
        final File template = docSource != null && docSource.isFile() ? docSource : null;
        runIo("Kaydediliyor…", new Job() {
            @Override
            public Object run() throws Exception {
                if (lower(f.getName()).endsWith(".docx")) {
                    OfficeEngines.saveDocx(f, txt, template);
                } else {
                    OfficeEngines.writeUtf8(f, txt);
                }
                return writeBackIfExternal(f);
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                if (lower(f.getName()).endsWith(".docx")) docSource = f;
                setStatus("Kaydedildi: " + f.getName() + result);
            }
        });
    }

    private void exportDocToPdf() {
        String name = docNameInput.getText().toString().trim();
        final String base = name.contains(".") ? name.substring(0, name.lastIndexOf('.')) : (name.isEmpty() ? "belge" : name);
        final String pdfName = base + ".pdf";
        final File pdfFile = new File(workDir, pdfName.replace('/', '_'));
        final String text = docEditor.getText().toString();
        runIo("PDF hazırlanıyor…", new Job() {
            @Override
            public Object run() throws Exception {
                int pages = PdfAndroidEngine.createPdfFromText(pdfFile, base, text);
                return new Object[]{pages, PdfAndroidEngine.renderPdfPage(pdfFile, 0)};
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                Object[] r = (Object[]) result;
                pdfNameInput.setText(pdfFile.getName());
                showRenderedPage((PdfAndroidEngine.RenderedPage) r[1]);
                setStatus("PDF dışa aktarıldı (" + r[0] + " sayfa): " + pdfFile.getName());
            }
        });
    }

    // ==================== 2. TABLO SEKMESİ (.xlsx / .csv + Formül) ====================

    private View buildSheetTab() {
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);

        sheetNameInput = makeField("tablo.xlsx", "Tablo adı (.xlsx / .csv)", false);
        col.addView(sheetNameInput, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));

        LinearLayout actions = new LinearLayout(this);
        actions.setOrientation(LinearLayout.HORIZONTAL);
        actions.setPadding(0, dp(6), 0, dp(6));
        actions.addView(makeBtn("Aç", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                openSheetFromWorkDir();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        sheetCalcBtn = makeBtn("Hesapla", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                toggleSheetEvaluate();
            }
        });
        actions.addView(sheetCalcBtn, weightLp(1.2f, ViewGroup.LayoutParams.WRAP_CONTENT));
        actions.addView(makeBtn("Kaydet", true, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                saveSheetToWorkDir();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(actions);
        col.addView(exportRow(sheetNameInput, "tablo.xlsx"));

        sheetFormulaBanner = new TextView(this);
        sheetFormulaBanner.setText("İpucu: =TOPLA(B2:B3), =YUVARLA(B2*1,18;2), =DÜŞEYARA(A2;D:E;2;0). "
                + "Başında sıfır olan numaralar (00123) metin olarak korunur.");
        sheetFormulaBanner.setTextSize(12f);
        sheetFormulaBanner.setPadding(dp(10), dp(8), dp(10), dp(8));
        sheetFormulaBanner.setBackground(cardBg(pal.primaryContainer, 0, 12));
        sheetFormulaBanner.setTextColor(pal.onPrimaryContainer);
        LinearLayout.LayoutParams banLp = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        banLp.bottomMargin = dp(6);
        col.addView(sheetFormulaBanner, banLp);

        ScrollView vScroll = new ScrollView(this);
        LinearLayout inner = new LinearLayout(this);
        inner.setOrientation(LinearLayout.VERTICAL);
        HorizontalScrollView hScroll = new HorizontalScrollView(this);
        sheetGrid = new LinearLayout(this);
        sheetGrid.setOrientation(LinearLayout.VERTICAL);
        hScroll.addView(sheetGrid);
        inner.addView(hScroll);
        sheetChartList = new LinearLayout(this);
        sheetChartList.setOrientation(LinearLayout.VERTICAL);
        sheetChartList.setPadding(0, dp(8), 0, dp(8));
        sheetChartList.setVisibility(View.GONE);
        inner.addView(sheetChartList);
        vScroll.addView(inner);
        col.addView(vScroll, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));
        rebuildSheetGrid();
        return col;
    }

    /** Izgarayı yüklenen verinin boyutuna göre (sınırlar içinde) yeniden kurar. */
    private void rebuildSheetGrid() {
        int maxR = -1;
        int maxC = -1;
        for (String key : sheetRawCells.keySet()) {
            String[] p = key.split(":");
            maxR = Math.max(maxR, Integer.parseInt(p[0]));
            maxC = Math.max(maxC, Integer.parseInt(p[1]));
        }
        sheetRows = Math.max(MIN_ROWS, Math.min(MAX_ROWS, maxR + 4));
        sheetCols = Math.max(MIN_COLS, Math.min(MAX_COLS, maxC + 2));
        sheetGrid.removeAllViews();
        sheetInputs = new EditText[sheetRows][sheetCols];

        LinearLayout hdr = new LinearLayout(this);
        hdr.setOrientation(LinearLayout.HORIZONTAL);
        hdr.addView(makeHeaderCell("#", dp(38)));
        for (int c = 0; c < sheetCols; c++) {
            hdr.addView(makeHeaderCell(FormulaEngine.indexToColLetters(c), dp(100)));
        }
        sheetGrid.addView(hdr);
        for (int r = 0; r < sheetRows; r++) {
            LinearLayout row = new LinearLayout(this);
            row.setOrientation(LinearLayout.HORIZONTAL);
            row.addView(makeHeaderCell(String.valueOf(r + 1), dp(38)));
            for (int c = 0; c < sheetCols; c++) {
                EditText cell = new EditText(this);
                cell.setSingleLine(true);
                cell.setTextSize(13f);
                cell.setPadding(dp(6), dp(4), dp(6), dp(4));
                cell.setBackground(cardBg(pal.surface, pal.outlineVariant, 0));
                cell.setTextColor(pal.onSurface);
                if (r == 0) cell.setTypeface(null, Typeface.BOLD);
                sheetInputs[r][c] = cell;
                row.addView(cell, new LinearLayout.LayoutParams(dp(100), dp(38)));
            }
            sheetGrid.addView(row);
        }
        refreshSheetGridUi();
    }

    private TextView makeHeaderCell(String label, int widthPx) {
        TextView tv = new TextView(this);
        tv.setText(label);
        tv.setGravity(Gravity.CENTER);
        tv.setTextSize(12f);
        tv.setTypeface(null, Typeface.BOLD);
        tv.setTextColor(pal.onVariant);
        tv.setBackground(cardBg(pal.container, pal.outlineVariant, 0));
        tv.setLayoutParams(new LinearLayout.LayoutParams(widthPx, dp(34)));
        return tv;
    }

    /** Tema değişince ızgarayı yeni renklerle yeniden kurar (değerler bellekte). */
    private void rebuildSheetGridColors() {
        pullSheetInputsToStore();
        rebuildSheetGrid();
    }

    /** Ekrandaki hücreleri belleğe alır. Izgaranın dışında kalan hücrelere dokunmaz. */
    private void pullSheetInputsToStore() {
        if (sheetShowEvaluated) return;
        for (int r = 0; r < sheetRows; r++) {
            for (int c = 0; c < sheetCols; c++) {
                String key = FormulaEngine.cellKey(r, c);
                String txt = sheetInputs[r][c].getText().toString();
                if (txt.trim().isEmpty()) sheetRawCells.remove(key);
                else sheetRawCells.put(key, txt.trim());
            }
        }
    }

    private void refreshSheetGridUi() {
        final Map<String, String> snapshot = sheetRawCells;
        FormulaEngine engine = new FormulaEngine(new FormulaEngine.CellProvider() {
            @Override
            public String getRawCell(int row, int col) {
                String v = snapshot.get(FormulaEngine.cellKey(row, col));
                return v != null ? v : "";
            }
        }, new FormulaEngine.BoundsProvider() {
            @Override
            public int rowCount() {
                int max = 0;
                for (String k : snapshot.keySet()) max = Math.max(max, Integer.parseInt(k.split(":")[0]) + 1);
                return Math.max(max, sheetRows);
            }
        });
        int formulas = 0;
        int errors = 0;
        for (int r = 0; r < sheetRows; r++) {
            for (int c = 0; c < sheetCols; c++) {
                EditText et = sheetInputs[r][c];
                String raw = sheetRawCells.get(FormulaEngine.cellKey(r, c));
                if (raw == null) raw = "";
                if (sheetShowEvaluated && raw.startsWith("=")) {
                    String val = FormulaEngine.formatDisplayValue(engine.evaluateCell(r, c));
                    et.setText(val);
                    boolean err = FormulaEngine.ERROR_CODES.contains(val);
                    et.setTextColor(err ? pal.error : pal.primary);
                    formulas++;
                    if (err) errors++;
                } else {
                    et.setText(sheetShowEvaluated && raw.startsWith("'") ? raw.substring(1) : raw);
                    et.setTextColor(pal.onSurface);
                }
                et.setEnabled(!sheetShowEvaluated);
            }
        }
        if (sheetShowEvaluated) {
            sheetFormulaBanner.setText(formulas == 0 ? "Formül hücresi bulunamadı."
                    : formulas + " formül hesaplandı" + (errors > 0 ? " • " + errors + " hücrede hata var (kırmızı)" : "."));
            sheetCalcBtn.setText("Formüller");
        } else {
            sheetCalcBtn.setText("Hesapla");
        }
    }

    private void toggleSheetEvaluate() {
        if (!sheetShowEvaluated) {
            pullSheetInputsToStore();
            sheetShowEvaluated = true;
            refreshSheetGridUi();
            showSheetCharts();
            setStatus("Formüller hesaplandı.");
        } else {
            sheetShowEvaluated = false;
            refreshSheetGridUi();
            setStatus("Formül düzenleme moduna geçildi.");
        }
    }

    private void openSheetFromWorkDir() {
        final File f = fileFrom(sheetNameInput, "tablo.xlsx");
        if (!f.isFile()) {
            setStatus("Tablo bulunamadı: " + f.getName());
            return;
        }
        final boolean isCsv = lower(f.getName()).endsWith(".csv");
        runIo("Tablo açılıyor…", new Job() {
            @Override
            public Object run() throws Exception {
                Map<String, String> loaded = isCsv ? OfficeEngines.readCsv(f) : OfficeEngines.readXlsx(f);
                int sheets = isCsv ? 1 : OfficeEngines.xlsxSheetCount(f);
                return new Object[]{loaded, sheets, isCsv ? null : OfficeEngines.xlsxCharts(f)};
            }
        }, new Done() {
            @Override
            @SuppressWarnings("unchecked")
            public void ok(Object result) {
                Object[] r = (Object[]) result;
                Map<String, String> loaded = (Map<String, String>) r[0];
                int sheets = (Integer) r[1];
                sheetRawCells.clear();
                sheetRawCells.putAll(loaded);
                sheetShowEvaluated = false;
                sheetSource = isCsv ? null : f;
                sheetCharts = (OfficeEngines.ChartBundle) r[2];
                rebuildSheetGrid();
                showSheetCharts();
                StringBuilder note = new StringBuilder("Tablo açıldı: " + f.getName());
                if (sheets > 1) note.append(" • yalnızca ilk sayfa düzenlenir, diğer ").append(sheets - 1).append(" sayfa korunur");
                if (sheetCharts != null && !sheetCharts.xmls.isEmpty()) {
                    note.append(" • ").append(sheetCharts.xmls.size()).append(" grafik");
                }
                int maxR = 0;
                int maxC = 0;
                for (String k : loaded.keySet()) {
                    String[] p = k.split(":");
                    maxR = Math.max(maxR, Integer.parseInt(p[0]) + 1);
                    maxC = Math.max(maxC, Integer.parseInt(p[1]) + 1);
                }
                if (maxR > sheetRows || maxC > sheetCols) {
                    note.append(" • ilk ").append(sheetRows).append("×").append(sheetCols)
                            .append(" hücre gösteriliyor, diğerleri kaydederken korunur");
                }
                setStatus(note.toString());
            }
        });
    }

    private void saveSheetToWorkDir() {
        pullSheetInputsToStore();
        String name = sheetNameInput.getText().toString().trim();
        if (name.isEmpty()) name = "tablo.xlsx";
        String low = lower(name);
        if (!low.endsWith(".xlsx") && !low.endsWith(".csv")) name += ".xlsx";
        sheetNameInput.setText(name);
        final File f = fileFrom(sheetNameInput, "tablo.xlsx");
        final Map<String, String> cells = new HashMap<String, String>(sheetRawCells);
        final File template = sheetSource != null && sheetSource.isFile() ? sheetSource : null;
        runIo("Tablo kaydediliyor…", new Job() {
            @Override
            public Object run() throws Exception {
                if (lower(f.getName()).endsWith(".csv")) {
                    OfficeEngines.writeCsv(f, cells, ';');
                } else {
                    OfficeEngines.saveXlsx(f, cells, template);
                }
                return writeBackIfExternal(f);
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                if (lower(f.getName()).endsWith(".xlsx")) sheetSource = f;
                showSheetCharts();
                setStatus("Tablo kaydedildi: " + f.getName() + result);
            }
        });
    }

    // ==================== 3. SUNU SEKMESİ (.pptx) ====================

    private View buildSlideTab() {
        ScrollView scroll = new ScrollView(this);
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);

        slideNameInput = makeField("sunu.pptx", "Sunu adı (.pptx)", false);
        col.addView(slideNameInput);

        LinearLayout actions = new LinearLayout(this);
        actions.setOrientation(LinearLayout.HORIZONTAL);
        actions.setPadding(0, dp(6), 0, dp(6));
        actions.addView(makeBtn("Aç", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                openPptxFromWorkDir();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        actions.addView(makeBtn("+ Slayt", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                storeCurrentSlide();
                slides.add(new OfficeEngines.SlideItem("Slayt " + (slides.size() + 1), "• Madde 1", ""));
                slideIndex = slides.size() - 1;
                loadCurrentSlide();
                setStatus("Yeni slayt eklendi (" + slides.size() + ")");
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        actions.addView(makeBtn("Kaydet", true, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                savePptxToWorkDir();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(actions);
        col.addView(exportRow(slideNameInput, "sunu.pptx"));

        // Slayt önizlemesi: dosyadaki şekiller (grafik, resim, tablo, metin kutusu) kendi yerinde
        slideImageDir = new File(getCacheDir(), "slayt");
        slideView = new ChartViews.SlideView(this);
        slideView.setElevation(dp(2));
        col.addView(slideView, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));

        LinearLayout nav = new LinearLayout(this);
        nav.setOrientation(LinearLayout.HORIZONTAL);
        nav.setGravity(Gravity.CENTER_VERTICAL);
        nav.setPadding(0, dp(8), 0, dp(8));
        nav.addView(makeBtn("‹ Önceki", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                moveSlide(-1);
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));

        slideCounterLbl = new TextView(this);
        slideCounterLbl.setGravity(Gravity.CENTER);
        slideCounterLbl.setTypeface(Typeface.create("sans-serif-medium", Typeface.NORMAL));
        bodyTexts.add(slideCounterLbl);
        nav.addView(slideCounterLbl, weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));

        nav.addView(makeBtn("Sonraki ›", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                moveSlide(1);
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(nav);

        slideTitleInput = makeField("", "Slayt başlığı", false);
        LinearLayout.LayoutParams stLp = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        stLp.bottomMargin = dp(6);
        col.addView(slideTitleInput, stLp);

        slideBodyInput = makeField("", "Slayt içeriği...", true);
        slideBodyInput.setMinLines(4);
        col.addView(slideBodyInput);

        Button previewRefresh = makeBtn("Önizlemeyi Güncelle", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                storeCurrentSlide();
                loadCurrentSlide();
            }
        });
        LinearLayout.LayoutParams prLp = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        prLp.topMargin = dp(6);
        col.addView(previewRefresh, prLp);

        loadCurrentSlide();
        scroll.addView(col);
        return scroll;
    }

    private void storeCurrentSlide() {
        if (slideIndex >= 0 && slideIndex < slides.size()) {
            slides.get(slideIndex).title = slideTitleInput.getText().toString();
            slides.get(slideIndex).body = slideBodyInput.getText().toString();
        }
    }

    private void loadCurrentSlide() {
        if (slides.isEmpty()) slides.add(new OfficeEngines.SlideItem("Slayt 1", "", ""));
        slideIndex = Math.max(0, Math.min(slideIndex, slides.size() - 1));
        OfficeEngines.SlideItem s = slides.get(slideIndex);
        slideTitleInput.setText(s.title);
        slideBodyInput.setText(s.body);
        slideView.setSlide(s, slideIndex + 1, darkMode);
        String counter = "Slayt " + (slideIndex + 1) + " / " + slides.size();
        slideCounterLbl.setText(counter);
    }

    private void moveSlide(int delta) {
        storeCurrentSlide();
        int next = slideIndex + delta;
        if (next >= 0 && next < slides.size()) {
            slideIndex = next;
            loadCurrentSlide();
        }
    }

    // ==================== 4. PDF SEKMESİ ====================

    private View buildPdfTab() {
        ScrollView scroll = new ScrollView(this);
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);

        pdfNameInput = makeField("rapor.pdf", "PDF dosya adı (.pdf)", false);
        col.addView(pdfNameInput);

        LinearLayout actions = new LinearLayout(this);
        actions.setOrientation(LinearLayout.HORIZONTAL);
        actions.setPadding(0, dp(6), 0, dp(6));
        actions.addView(makeBtn("PDF Aç", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                openPdfPage(0);
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        actions.addView(makeBtn("PDF Oluştur", true, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                createQuickPdf();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(actions);
        col.addView(exportRow(pdfNameInput, "rapor.pdf"));

        pdfTextInput = makeField(
                "EFOS-Ofis Mobil üzerinden üretilen Türkçe PDF raporu (ŞİĞÜÖÇ).",
                "Yeni PDF oluşturmak için metin girin...",
                true
        );
        pdfTextInput.setMinLines(2);
        col.addView(pdfTextInput);

        LinearLayout nav = new LinearLayout(this);
        nav.setOrientation(LinearLayout.HORIZONTAL);
        nav.setGravity(Gravity.CENTER_VERTICAL);
        nav.setPadding(0, dp(6), 0, dp(6));
        nav.addView(makeBtn("‹ Önceki", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                if (pdfPageIndex > 0) openPdfPage(pdfPageIndex - 1);
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));

        pdfPageLbl = new TextView(this);
        pdfPageLbl.setText("Sayfa 0 / 0");
        pdfPageLbl.setGravity(Gravity.CENTER);
        pdfPageLbl.setTypeface(null, Typeface.BOLD);
        nav.addView(pdfPageLbl, weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));

        nav.addView(makeBtn("Sonraki ›", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                if (pdfPageIndex + 1 < pdfTotalPages) openPdfPage(pdfPageIndex + 1);
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(nav);

        pdfImageView = new ImageView(this);
        pdfImageView.setAdjustViewBounds(true);
        pdfImageView.setScaleType(ImageView.ScaleType.FIT_CENTER);
        pdfImageView.setBackground(cardBg(Color.WHITE, pal.outlineVariant, 12));
        pdfImageView.setMinimumHeight(dp(260));
        col.addView(pdfImageView, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT));

        scroll.addView(col);
        return scroll;
    }

    // ==================== 5. ZIP & DOSYALAR SEKMESİ ====================

    private View buildZipTab() {
        LinearLayout col = new LinearLayout(this);
        col.setOrientation(LinearLayout.VERTICAL);

        zipNameInput = makeField("efos_paket.zip", "ZIP arşiv adı (.zip)", false);
        col.addView(zipNameInput);

        LinearLayout actions = new LinearLayout(this);
        actions.setOrientation(LinearLayout.HORIZONTAL);
        actions.setPadding(0, dp(6), 0, dp(6));

        actions.addView(makeBtn("Listele", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                listZipArchive();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));

        actions.addView(makeBtn("Ayıkla", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                extractZipArchive();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));

        actions.addView(makeBtn("Paketle", true, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                packWorkDirToZip();
            }
        }), weightLp(1f, ViewGroup.LayoutParams.WRAP_CONTENT));
        col.addView(actions);
        col.addView(exportRow(zipNameInput, "efos_paket.zip"));

        Button listDirBtn = makeBtn("Çalışma Klasöründeki Dosyaları Göster", false, new View.OnClickListener() {
            @Override
            public void onClick(View v) {
                showWorkDirFiles();
            }
        });
        LinearLayout.LayoutParams dLp = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        dLp.bottomMargin = dp(6);
        col.addView(listDirBtn, dLp);

        ScrollView logScroll = new ScrollView(this);
        logScroll.setBackground(cardBg(pal.surface, pal.outlineVariant, 12));
        cards.add(logScroll);
        zipLogView = new TextView(this);
        zipLogView.setText("ZIP ayıklamak, listelemek veya çalışma belgelerinizi paketlemek için butonları kullanın.");
        zipLogView.setTextSize(13f);
        zipLogView.setTextColor(pal.onSurface);
        bodyTexts.add(zipLogView);
        zipLogView.setPadding(dp(12), dp(10), dp(12), dp(10));
        logScroll.addView(zipLogView);
        col.addView(logScroll, new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));
        return col;
    }

    private void openPptxFromWorkDir() {
        final File f = fileFrom(slideNameInput, "sunu.pptx");
        if (!f.isFile()) {
            setStatus("Sunu bulunamadı: " + f.getName());
            return;
        }
        runIo("Sunu açılıyor…", new Job() {
            @Override
            public Object run() throws Exception {
                // Görünüm için resimler önbelleğe çıkarılır (eski oturumunkiler silinir)
                File[] old = slideImageDir.listFiles();
                if (old != null) for (File o : old) o.delete();
                slideImageDir.mkdirs();
                return OfficeEngines.readPptx(f, slideImageDir);
            }
        }, new Done() {
            @Override
            @SuppressWarnings("unchecked")
            public void ok(Object result) {
                slides.clear();
                slides.addAll((List<OfficeEngines.SlideItem>) result);
                slideIndex = 0;
                slideSource = f;
                loadCurrentSlide();
                int charts = 0;
                for (OfficeEngines.SlideItem it : slides) {
                    for (OfficeEngines.SlideShape sh : it.shapes) if ("chart".equals(sh.kind)) charts++;
                }
                setStatus("Sunu açıldı (" + slides.size() + " slayt" + (charts > 0 ? ", " + charts + " grafik" : "")
                        + "): " + f.getName());
            }
        });
    }

    private void savePptxToWorkDir() {
        storeCurrentSlide();
        loadCurrentSlide();
        String name = slideNameInput.getText().toString().trim();
        if (name.isEmpty()) name = "sunu.pptx";
        if (!lower(name).endsWith(".pptx")) name += ".pptx";
        slideNameInput.setText(name);
        final File f = fileFrom(slideNameInput, "sunu.pptx");
        final List<OfficeEngines.SlideItem> copy = new ArrayList<OfficeEngines.SlideItem>();
        for (OfficeEngines.SlideItem s : slides) copy.add(new OfficeEngines.SlideItem(s.title, s.body, s.notes));
        final File template = slideSource != null && slideSource.isFile() ? slideSource : null;
        runIo("Sunu kaydediliyor…", new Job() {
            @Override
            public Object run() throws Exception {
                OfficeEngines.savePptx(f, copy, template);
                return writeBackIfExternal(f);
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                slideSource = f;
                setStatus("Sunu kaydedildi (" + copy.size() + " slayt): " + f.getName() + result);
            }
        });
    }

    private void showRenderedPage(PdfAndroidEngine.RenderedPage res) {
        pdfPageIndex = res.pageIndex;
        pdfTotalPages = res.totalPages;
        pdfImageView.setImageBitmap(res.bitmap);
        pdfPageLbl.setText("Sayfa " + (pdfPageIndex + 1) + " / " + pdfTotalPages);
    }

    private void openPdfPage(final int pageIdx) {
        final File f = fileFrom(pdfNameInput, "rapor.pdf");
        if (!f.isFile()) {
            setStatus("PDF bulunamadı: " + f.getName());
            return;
        }
        runIo("PDF yükleniyor…", new Job() {
            @Override
            public Object run() throws Exception {
                return PdfAndroidEngine.renderPdfPage(f, pageIdx);
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                showRenderedPage((PdfAndroidEngine.RenderedPage) result);
                setStatus("PDF yüklendi: " + f.getName() + " (Sayfa " + (pdfPageIndex + 1) + "/" + pdfTotalPages + ")");
            }
        });
    }

    private void createQuickPdf() {
        String name = pdfNameInput.getText().toString().trim();
        if (name.isEmpty()) name = "rapor.pdf";
        if (!lower(name).endsWith(".pdf")) name += ".pdf";
        pdfNameInput.setText(name);
        final File f = fileFrom(pdfNameInput, "rapor.pdf");
        final String title = f.getName().substring(0, f.getName().length() - 4);
        final String text = pdfTextInput.getText().toString();
        runIo("PDF oluşturuluyor…", new Job() {
            @Override
            public Object run() throws Exception {
                int pages = PdfAndroidEngine.createPdfFromText(f, title, text);
                return new Object[]{pages, PdfAndroidEngine.renderPdfPage(f, 0)};
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                Object[] r = (Object[]) result;
                showRenderedPage((PdfAndroidEngine.RenderedPage) r[1]);
                setStatus("PDF oluşturuldu (" + r[0] + " sayfa): " + f.getName());
            }
        });
    }

    private static String describeEntries(List<OfficeEngines.ZipEntryInfo> entries) {
        StringBuilder sb = new StringBuilder();
        for (OfficeEngines.ZipEntryInfo e : entries) {
            sb.append(e.isDir ? "[KLASÖR] " : "").append(e.name).append(" (").append(e.size).append(" B)\n");
        }
        return sb.length() > 0 ? sb.toString() : "(Arşiv boş)";
    }

    private void listZipArchive() {
        final File f = fileFrom(zipNameInput, "efos_paket.zip");
        if (!f.isFile()) {
            setStatus("ZIP bulunamadı: " + f.getName());
            return;
        }
        runIo("ZIP okunuyor…", new Job() {
            @Override
            public Object run() throws Exception {
                return OfficeEngines.listZip(f);
            }
        }, new Done() {
            @Override
            @SuppressWarnings("unchecked")
            public void ok(Object result) {
                List<OfficeEngines.ZipEntryInfo> entries = (List<OfficeEngines.ZipEntryInfo>) result;
                zipLogView.setText(describeEntries(entries));
                setStatus("ZIP listelendi: " + entries.size() + " öğe");
            }
        });
    }

    private void extractZipArchive() {
        final File f = fileFrom(zipNameInput, "efos_paket.zip");
        if (!f.isFile()) {
            setStatus("ZIP bulunamadı: " + f.getName());
            return;
        }
        String name = f.getName();
        String stem = name.contains(".") ? name.substring(0, name.lastIndexOf('.')) : name;
        final File outDir = new File(workDir, stem + "_ayiklanan");
        runIo("ZIP ayıklanıyor…", new Job() {
            @Override
            public Object run() throws Exception {
                return OfficeEngines.extractZip(f, outDir);
            }
        }, new Done() {
            @Override
            @SuppressWarnings("unchecked")
            public void ok(Object result) {
                List<File> files = (List<File>) result;
                StringBuilder sb = new StringBuilder();
                for (File ef : files) sb.append("• ").append(outDir.getName()).append("/").append(ef.getName()).append("\n");
                zipLogView.setText(sb.length() > 0 ? sb.toString() : "(Ayıklanacak dosya bulunamadı)");
                setStatus(files.size() + " dosya ayıklandı → " + outDir.getName());
            }
        });
    }

    private void packWorkDirToZip() {
        String name = zipNameInput.getText().toString().trim();
        if (name.isEmpty()) name = "efos_paket.zip";
        if (!lower(name).endsWith(".zip")) name += ".zip";
        zipNameInput.setText(name);
        final File outZip = fileFrom(zipNameInput, "efos_paket.zip");
        runIo("ZIP oluşturuluyor…", new Job() {
            @Override
            public Object run() throws Exception {
                int count = OfficeEngines.createZip(Collections.singletonList(workDir), outZip, true);
                return new Object[]{count, OfficeEngines.listZip(outZip)};
            }
        }, new Done() {
            @Override
            @SuppressWarnings("unchecked")
            public void ok(Object result) {
                Object[] r = (Object[]) result;
                zipLogView.setText(describeEntries((List<OfficeEngines.ZipEntryInfo>) r[1]));
                setStatus("ZIP oluşturuldu (" + r[0] + " dosya): " + outZip.getName());
            }
        });
    }

    private void showWorkDirFiles() {
        File[] files = workDir.listFiles();
        if (files == null || files.length == 0) {
            zipLogView.setText("Çalışma klasörü henüz boş. Belge, Tablo, Sunu veya PDF kaydedin.");
            setStatus("Klasörde dosya yok.");
            return;
        }
        Arrays.sort(files);
        StringBuilder sb = new StringBuilder();
        for (File f : files) {
            if (f.getName().endsWith(".efos-tmp") || f.getName().endsWith(".efos-new")) continue;
            sb.append(f.isDirectory() ? "[KLASÖR] " : "• ")
                    .append(f.getName())
                    .append(f.isDirectory() ? "" : " (" + f.length() + " B)")
                    .append(externalSources.containsKey(f.getAbsolutePath()) ? "  ↔ telefondaki dosyaya bağlı" : "")
                    .append("\n");
        }
        sb.append("\nNot: Bu klasör uygulamaya özeldir ve uygulama kaldırılınca silinir. "
                + "Kalıcı saklamak için \"Telefona Kaydet…\" veya \"Paylaş\" kullanın.");
        zipLogView.setText(sb.toString());
        setStatus("Klasör tarandı: " + files.length + " öğe");
    }

    // ==================== SİSTEM DOSYA SEÇİCİ (SAF) ====================

    private void launchSystemFilePicker() {
        Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        intent.addCategory(Intent.CATEGORY_OPENABLE);
        intent.setType("*/*");
        intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION
                | Intent.FLAG_GRANT_WRITE_URI_PERMISSION
                | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);
        startActivityForResult(intent, REQ_OPEN_DOCUMENT);
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (resultCode != RESULT_OK || data == null || data.getData() == null) return;
        final Uri uri = data.getData();

        if (requestCode == REQ_EXPORT_DOCUMENT) {
            final File src = pendingExport;
            pendingExport = null;
            if (src == null) return;
            runIo("Telefona kaydediliyor…", new Job() {
                @Override
                public Object run() throws Exception {
                    copyFileToUri(src, uri);
                    return null;
                }
            }, new Done() {
                @Override
                public void ok(Object result) {
                    setStatus("Telefona kaydedildi: " + resolveDisplayName(uri));
                }
            });
            return;
        }
        if (requestCode != REQ_OPEN_DOCUMENT) return;

        boolean writable = false;
        try {
            getContentResolver().takePersistableUriPermission(uri,
                    Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION);
            writable = true;
        } catch (SecurityException ex) {
            try {
                getContentResolver().takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION);
            } catch (SecurityException ignored) {
                // Kalıcı izin verilmedi; yine de bu oturumda okunabilir
            }
        }
        final boolean canWriteBack = writable;
        final String fileName = resolveDisplayName(uri).replace('/', '_').replace('\\', '_');
        final File dest = new File(workDir, fileName);
        runIo("İçe aktarılıyor: " + fileName + "…", new Job() {
            @Override
            public Object run() throws Exception {
                byte[] buf = new byte[16384];
                File tmp = new File(dest.getAbsolutePath() + ".efos-tmp");
                try (InputStream in = getContentResolver().openInputStream(uri);
                     FileOutputStream out = new FileOutputStream(tmp)) {
                    if (in == null) throw new IllegalStateException("Dosya okunamadı");
                    int n;
                    while ((n = in.read(buf)) >= 0) out.write(buf, 0, n);
                }
                if (!tmp.renameTo(dest)) {
                    dest.delete();
                    if (!tmp.renameTo(dest)) throw new IllegalStateException("Dosya kopyalanamadı");
                }
                return null;
            }
        }, new Done() {
            @Override
            public void ok(Object result) {
                if (canWriteBack) externalSources.put(dest.getAbsolutePath(), uri);
                else externalSources.remove(dest.getAbsolutePath());
                String low = lower(fileName);
                if (low.endsWith(".docx") || low.endsWith(".md") || low.endsWith(".txt")) {
                    docNameInput.setText(fileName);
                    selectTab(0);
                    openDocFromWorkDir();
                } else if (low.endsWith(".xlsx") || low.endsWith(".csv")) {
                    sheetNameInput.setText(fileName);
                    selectTab(1);
                    openSheetFromWorkDir();
                } else if (low.endsWith(".pptx")) {
                    slideNameInput.setText(fileName);
                    selectTab(2);
                    openPptxFromWorkDir();
                } else if (low.endsWith(".pdf")) {
                    pdfNameInput.setText(fileName);
                    selectTab(3);
                    openPdfPage(0);
                } else if (low.endsWith(".zip")) {
                    zipNameInput.setText(fileName);
                    selectTab(4);
                    listZipArchive();
                } else {
                    setStatus("İçe aktarıldı: " + fileName);
                }
            }
        });
    }

    private String resolveDisplayName(Uri uri) {
        try (Cursor c = getContentResolver().query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) {
                String name = c.getString(0);
                if (name != null && !name.trim().isEmpty()) return name;
            }
        } catch (Exception ignored) {
            // ad okunamazsa aşağıdaki varsayılan kullanılır
        }
        return "dosya_" + System.currentTimeMillis();
    }
}
