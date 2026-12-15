package com.kopl.ncstock

import android.Manifest
import android.animation.ValueAnimator
import android.content.Context
import android.content.Intent
import android.content.SharedPreferences
import android.content.pm.PackageManager
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.graphics.Color
import android.graphics.Matrix
import android.graphics.Rect
import android.graphics.Typeface
import android.graphics.drawable.GradientDrawable
import android.media.AudioManager
import android.media.ToneGenerator
import android.net.Uri
import android.os.Bundle
import android.os.Vibrator
import android.text.Editable
import android.text.InputType
import android.text.TextWatcher
import android.util.Size
import android.view.Gravity
import android.view.MotionEvent
import android.view.View
import android.widget.*
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.IntentSenderRequest
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AlertDialog
import androidx.appcompat.app.AppCompatActivity
import androidx.camera.core.Camera
import androidx.camera.core.CameraSelector
import androidx.camera.core.ExperimentalGetImage
import androidx.camera.core.FocusMeteringAction
import androidx.camera.core.ImageAnalysis
import androidx.camera.core.ImageCapture
import androidx.camera.core.ImageCaptureException
import androidx.camera.core.ImageProxy
import androidx.camera.core.Preview
import androidx.camera.lifecycle.ProcessCameraProvider
import androidx.camera.view.PreviewView
import androidx.core.content.ContextCompat
import androidx.core.content.FileProvider
import com.google.mlkit.vision.barcode.BarcodeScanning
import com.google.mlkit.vision.common.InputImage
import com.google.mlkit.vision.documentscanner.GmsDocumentScannerOptions
import com.google.mlkit.vision.documentscanner.GmsDocumentScanning
import com.google.mlkit.vision.documentscanner.GmsDocumentScanningResult
import com.google.mlkit.vision.text.Text
import com.google.mlkit.vision.text.TextRecognition
import com.google.mlkit.vision.text.latin.TextRecognizerOptions
import org.json.JSONArray
import org.json.JSONObject
import java.io.ByteArrayOutputStream
import java.io.File
import java.text.SimpleDateFormat
import java.util.Calendar
import java.util.Date
import java.util.Locale
import java.util.concurrent.Executors
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

/* ================= DATA ================= */
class Roll(var roll: String, var gauge: String, var width: String, var len: Double, var gw: Double, var nw: Double,
           var status: String, var inAt: Long, var outAt: Long) {
    fun json(): JSONObject = JSONObject().put("roll", roll).put("gauge", gauge).put("width", width).put("len", len)
        .put("gw", gw).put("nw", nw).put("status", status).put("inAt", inAt).put("outAt", outAt)
    fun dup() = Roll(roll, gauge, width, len, gw, nw, status, inAt, outAt)
    companion object {
        fun from(o: JSONObject) = Roll(o.getString("roll"), o.getString("gauge"), o.getString("width"), o.getDouble("len"),
            o.getDouble("gw"), o.getDouble("nw"), o.getString("status"), o.getLong("inAt"), o.getLong("outAt"))
    }
}

class Entry(val t: Long, val type: String, var roll: String, val gauge: String, val width: String, val nw: Double, val prev: Roll?) {
    fun json(): JSONObject {
        val o = JSONObject().put("t", t).put("type", type).put("roll", roll).put("gauge", gauge).put("width", width).put("nw", nw)
        if (prev != null) o.put("prev", prev.json())
        return o
    }
    companion object {
        fun from(o: JSONObject): Entry {
            val p = o.optJSONObject("prev")
            return Entry(o.getLong("t"), o.getString("type"), o.getString("roll"), o.getString("gauge"),
                o.getString("width"), o.getDouble("nw"), if (p != null) Roll.from(p) else null)
        }
    }
}

object Store {
    lateinit var sp: SharedPreferences
    var rolls = LinkedHashMap<String, Roll>()
    var logs = ArrayList<Entry>()

    fun load(c: Context) {
        sp = c.getSharedPreferences("nc", Context.MODE_PRIVATE)
        try { parse(sp.getString("db", "{}") ?: "{}") } catch (e: Exception) {}
    }
    fun parse(s: String) {
        val o = JSONObject(s)
        val r = LinkedHashMap<String, Roll>()
        val ro = o.optJSONObject("rolls")
        if (ro != null) { val it = ro.keys(); while (it.hasNext()) { val k = it.next(); r[k] = Roll.from(ro.getJSONObject(k)) } }
        val l = ArrayList<Entry>()
        val la = o.optJSONArray("logs")
        if (la != null) for (i in 0 until la.length()) l.add(Entry.from(la.getJSONObject(i)))
        rolls = r; logs = l
    }
    fun dump(): String {
        val r = JSONObject(); for ((k, v) in rolls) r.put(k, v.json())
        val l = JSONArray(); for (e in logs) l.put(e.json())
        return JSONObject().put("rolls", r).put("logs", l).toString()
    }
    fun save() { sp.edit().putString("db", dump()).apply() }

    fun commit(type: String, key: String, d: Roll?): String {
        val ex = rolls[key]; val now = System.currentTimeMillis()
        if (type == "IN") {
            if (ex != null && ex.status == "IN") return "dup"
            val r = Roll(key, d!!.gauge, d.width, d.len, d.gw, d.nw, "IN", now, 0)
            rolls[key] = r
            logs.add(0, Entry(now, "IN", key, r.gauge, r.width, r.nw, ex?.dup()))
        } else {
            if (ex == null) return "none"
            if (ex.status == "OUT") return "dup"
            val prev = ex.dup(); ex.status = "OUT"; ex.outAt = now
            logs.add(0, Entry(now, "OUT", key, ex.gauge, ex.width, ex.nw, prev))
        }
        save(); return "ok"
    }
    fun undo() {
        if (logs.isEmpty()) return
        val l = logs[0]; val p = l.prev
        if (p != null) rolls[l.roll] = p else rolls.remove(l.roll)
        logs.removeAt(0); save()
    }
}

/* ================= EXCEL (.xlsx) ================= */
object Xl {
    class Sheet(val name: String, val widths: List<Int>) {
        val rows = ArrayList<Pair<Int, List<Any?>>>()
        fun add(style: Int, vararg c: Any?) { rows.add(Pair(style, c.toList())) }
    }
    private const val NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    private const val STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B3A6B"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""

    private fun esc(s: String) = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\"", "&quot;")
    private fun col(i: Int): String { var n = i; var s = ""; do { s = ('A' + n % 26) + s; n = n / 26 - 1 } while (n >= 0); return s }

    private fun sheetXml(s: Sheet): String {
        val sb = StringBuilder()
        sb.append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"$NS\"><cols>")
        s.widths.forEachIndexed { i, w -> sb.append("<col min=\"${i + 1}\" max=\"${i + 1}\" width=\"$w\" customWidth=\"1\"/>") }
        sb.append("</cols><sheetData>")
        s.rows.forEachIndexed { ri, row ->
            sb.append("<row r=\"${ri + 1}\">")
            row.second.forEachIndexed { ci, v ->
                if (v != null && v.toString().isNotEmpty()) {
                    val ref = col(ci) + (ri + 1)
                    if (v is Number) sb.append("<c r=\"$ref\" s=\"${row.first}\"><v>$v</v></c>")
                    else sb.append("<c r=\"$ref\" t=\"inlineStr\" s=\"${row.first}\"><is><t xml:space=\"preserve\">${esc(v.toString())}</t></is></c>")
                }
            }
            sb.append("</row>")
        }
        sb.append("</sheetData></worksheet>")
        return sb.toString()
    }

    fun build(sheets: List<Sheet>): ByteArray {
        val bo = ByteArrayOutputStream()
        ZipOutputStream(bo).use { z ->
            fun put(n: String, s: String) { z.putNextEntry(ZipEntry(n)); z.write(s.toByteArray(Charsets.UTF_8)); z.closeEntry() }
            val h = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            val ct = StringBuilder(h + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>")
            sheets.forEachIndexed { i, _ -> ct.append("<Override PartName=\"/xl/worksheets/sheet${i + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>") }
            ct.append("</Types>")
            put("[Content_Types].xml", ct.toString())
            put("_rels/.rels", h + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>")
            val wb = StringBuilder(h + "<workbook xmlns=\"$NS\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>")
            val rel = StringBuilder(h + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">")
            sheets.forEachIndexed { i, s ->
                wb.append("<sheet name=\"${esc(s.name)}\" sheetId=\"${i + 1}\" r:id=\"rId${i + 1}\"/>")
                rel.append("<Relationship Id=\"rId${i + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet${i + 1}.xml\"/>")
                put("xl/worksheets/sheet${i + 1}.xml", sheetXml(s))
            }
            rel.append("<Relationship Id=\"rId${sheets.size + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>")
            wb.append("</sheets></workbook>")
            put("xl/workbook.xml", wb.toString())
            put("xl/_rels/workbook.xml.rels", rel.toString())
            put("xl/styles.xml", STYLES)
        }
        return bo.toByteArray()
    }
}

/* ================= PARSING ================= */
class L(val text: String, val box: Rect)

val F = listOf("roll", "gauge", "width", "len", "gw", "nw")
val IC = RegexOption.IGNORE_CASE
val LB = mapOf(
    "roll" to Regex("ROLL\\s*/?\\s*(REEL)?\\s*(NO\\.?|NUMBER|#)?|REEL\\s*(NO\\.?)?", IC),
    "gauge" to Regex("THICK(NESS)?\\s*/?\\s*(GAUGE)?|GAUGE", IC),
    "width" to Regex("WIDTH", IC),
    "len" to Regex("LENGTH(\\s*/?\\s*MTRS?\\.?)?|\\bLEN\\b", IC),
    "gw" to Regex("GROSS\\s*(WT\\.?|WEIGHT)?(\\s*\\(?KGS?\\)?)?", IC),
    "nw" to Regex("\\bNET\\s*(WT\\.?|WEIGHT)?(\\s*\\(?KGS?\\)?)?", IC))
val NUMV = Regex("\\d+([.,]\\d+)?")
val VL = mapOf(
    "roll" to Regex("(?=[A-Z0-9\\-/]*\\d)[A-Z0-9][A-Z0-9\\-/]{2,}", IC),
    "gauge" to Regex("\\d+\\s*/?\\s*[A-Z]{3,6}|\\d+", IC),
    "width" to Regex("\\d+(\\s*/\\s*[\\d.]+\\s*[\"”'″]*)?"),
    "len" to NUMV, "gw" to NUMV, "nw" to NUMV)
val FB = mapOf(
    "roll" to Regex("(?:ROLL|REEL)[^A-Z0-9\\n]{0,6}(?:REEL)?[^A-Z0-9\\n]{0,6}(?:NO\\.?|NUMBER)?[^A-Z0-9\\n]{0,6}((?=[A-Z0-9\\-/]*\\d)[A-Z0-9][A-Z0-9\\-/]{2,})", IC),
    "gauge" to Regex("(?:THICK(?:NESS)?|GAUGE)[^0-9\\n]{0,20}(\\d+\\s*/?\\s*[A-Z]{0,6})", IC),
    "width" to Regex("WIDTH[^0-9\\n]{0,15}(\\d+(?:\\s*/\\s*[\\d.]+\\s*[\"”'″]*)?)", IC),
    "len" to Regex("LEN(?:GTH)?[^0-9\\n]{0,20}(\\d+(?:[.,]\\d+)?)", IC),
    "gw" to Regex("GROSS[^0-9\\n]{0,20}(\\d+(?:[.,]\\d+)?)", IC),
    "nw" to Regex("\\bNET[^0-9\\n]{0,20}(\\d+(?:[.,]\\d+)?)", IC))

fun parseRaw(ls: List<L>): Map<String, String> {
    val f = HashMap<String, String>()
    for (k in F) {
        for (l in ls) {
            val m = LB[k]!!.find(l.text) ?: continue
            val b = l.box
            val after = l.text.substring(m.range.last + 1).trimStart(' ', ':', '.', '-', '=', '|', '_')
            var v: String? = VL[k]!!.find(after)?.value
            if (v == null) {
                val right = ls.filter { it !== l && it.box.centerY() >= b.top && it.box.centerY() <= b.bottom && it.box.left >= b.right - b.width() / 4 }
                    .minByOrNull { it.box.left }
                if (right != null) v = VL[k]!!.find(right.text)?.value
            }
            if (v == null) {
                val below = ls.filter { it !== l && it.box.top >= b.bottom - b.height() / 2 && it.box.top < b.bottom + b.height() * 2 && Math.abs(it.box.left - b.left) < b.width() }
                    .minByOrNull { it.box.top }
                if (below != null) v = VL[k]!!.find(below.text)?.value
            }
            if (v != null) { f[k] = v; break }
        }
    }
    return f
}

fun extract(t: Text): Map<String, String> {
    val ls = ArrayList<L>()
    for (b in t.textBlocks) for (l in b.lines) { val bb = l.boundingBox ?: continue; ls.add(L(l.text, bb)) }
    val raw = HashMap(parseRaw(ls))
    for (k in F) {
        if (raw[k].isNullOrEmpty()) {
            val v = FB[k]!!.find(t.text)?.groupValues?.getOrNull(1)
            if (!v.isNullOrEmpty()) raw[k] = v
        }
    }
    return norm(raw)
}

fun norm(f: Map<String, String>): Map<String, String> {
    val o = HashMap<String, String>()
    o["roll"] = (f["roll"] ?: "").uppercase().replace(Regex("[^A-Z0-9\\-/]"), "")
    o["gauge"] = (f["gauge"] ?: "").replace(Regex("\\s+"), "").uppercase().replace(Regex("^(\\d+)/?([A-Z]+)$"), "$1/$2")
    o["width"] = (f["width"] ?: "").replace(Regex("\\s+"), "")
    for (k in listOf("len", "gw", "nw")) {
        val n = (f[k] ?: "").replace(',', '.').toDoubleOrNull() ?: 0.0
        o[k] = if (n > 0) n.toString().removeSuffix(".0") else ""
    }
    return o
}

fun valid(d: Map<String, String>): Boolean {
    val nw = d["nw"]?.toDoubleOrNull() ?: 0.0
    val gw = d["gw"]?.toDoubleOrNull() ?: 0.0
    val r = d["roll"] ?: ""
    return r.length >= 3 && r.any { it.isDigit() } && !d["gauge"].isNullOrEmpty() && !d["width"].isNullOrEmpty() &&
        nw > 0 && nw < 5000 && (gw == 0.0 || gw >= nw)
}

fun toRoll(d: Map<String, String>) = Roll(d["roll"]!!, d["gauge"]!!, d["width"]!!, d["len"]?.toDoubleOrNull() ?: 0.0,
    d["gw"]?.toDoubleOrNull() ?: 0.0, d["nw"]?.toDoubleOrNull() ?: 0.0, "IN", 0, 0)

fun lev(a: String, b: String): Int {
    if (Math.abs(a.length - b.length) > 1) return 2
    val p = IntArray(b.length + 1) { it }
    for (i in 1..a.length) {
        var prev = p[0]; p[0] = i
        for (j in 1..b.length) {
            val t = p[j]
            p[j] = minOf(p[j] + 1, p[j - 1] + 1, prev + (if (a[i - 1] == b[j - 1]) 0 else 1))
            prev = t
        }
    }
    return p[b.length]
}

fun fmt(d: Double): String = String.format(Locale.US, "%.1f", d)
fun r1(d: Double): Double = Math.round(d * 10.0) / 10.0
fun numStr(d: Double): String = if (d == 0.0) "" else d.toString().removeSuffix(".0")

class ScanItem(val bmp: Bitmap?, val jpg: ByteArray?, var f: MutableMap<String, String>, val text: String, val bc: String) {
    var key: String? = null
    var state = 1
    var msg = ""
}

/* ================= ACTIVITY ================= */
class MainActivity : AppCompatActivity() {
    private val BLUE = 0xFF0B3A6B.toInt(); private val BLUE2 = 0xFF1E6FB8.toInt()
    private val GREEN = 0xFF16A34A.toInt(); private val ORANGE = 0xFFEA580C.toInt(); private val RED = 0xFFDC2626.toInt()
    private val AMBER = 0xFFD97706.toInt(); private val BG = 0xFFF4F6FA.toInt(); private val TXT = 0xFF0F172A.toInt()
    private val SUB = 0xFF64748B.toInt(); private val LINE = 0xFFE2E8F0.toInt()
    private val XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    private lateinit var homeV: ScrollView
    private lateinit var homeCol: LinearLayout
    private lateinit var stockV: LinearLayout
    private lateinit var stockList: LinearLayout
    private lateinit var chipRow: LinearLayout
    private lateinit var histV: LinearLayout
    private lateinit var histList: LinearLayout
    private lateinit var histChips: LinearLayout
    private lateinit var moreV: ScrollView
    private lateinit var moreCol: LinearLayout
    private lateinit var navs: List<TextView>
    private lateinit var fab: TextView
    private lateinit var reviewV: LinearLayout
    private lateinit var reviewList: LinearLayout
    private lateinit var reviewTitle: TextView
    private lateinit var reviewSub: TextView
    private lateinit var confirmBtn: TextView
    private lateinit var loadingV: FrameLayout
    private lateinit var loadingTv: TextView

    // camera screen
    private lateinit var camV: FrameLayout
    private lateinit var pv: PreviewView
    private lateinit var guide: View
    private lateinit var flashV: View
    private lateinit var camTitle: TextView
    private lateinit var camHint: TextView
    private lateinit var camInfo: TextView
    private lateinit var torchB: TextView
    private lateinit var autoB: TextView
    private lateinit var doneB: TextView
    private lateinit var thumbB: ImageView
    private lateinit var shutterB: FrameLayout
    private var provider: ProcessCameraProvider? = null
    private var camera: Camera? = null
    private var imageCapture: ImageCapture? = null
    private var autoOn = true
    private var torchOn = false
    private var capturing = false
    private var camBusy = false
    @Volatile private var camActive = false
    private var lastFrameAt = 0L
    private var lastAutoAt = 0L
    private var stableCount = 0
    private val camBatch = ArrayList<ScanItem>()
    private val camExec = Executors.newSingleThreadExecutor()
    private val analysisExec = Executors.newSingleThreadExecutor()

    private var tab = 0
    private var scanMode = "IN"
    private var stockFilter = "IN"
    private var histFilter = ""
    private var query = ""
    private var stockLimit = 60
    private var histLimit = 60
    private var pending = ByteArray(0)
    private val expanded = HashSet<String>()
    private val reviewItems = ArrayList<ScanItem>()
    private val recog = TextRecognition.getClient(TextRecognizerOptions.DEFAULT_OPTIONS)
    private val barc = BarcodeScanning.getClient()
    private var tg: ToneGenerator? = null
    private val df = SimpleDateFormat("dd MMM, HH:mm", Locale.getDefault())

    private val camPerm = registerForActivityResult(ActivityResultContracts.RequestPermission()) { ok ->
        if (ok) openCamera() else toast("Camera permission chahiye (Settings > Apps > NC Stock)")
    }
    private val scanLauncher = registerForActivityResult(ActivityResultContracts.StartIntentSenderForResult()) { res ->
        if (res.resultCode == RESULT_OK) {
            val r = GmsDocumentScanningResult.fromActivityResultIntent(res.data)
            val pages = r?.pages
            if (pages != null && pages.isNotEmpty()) processPages(pages.map { it.imageUri })
        }
    }
    private val saver = registerForActivityResult(ActivityResultContracts.CreateDocument("*/*")) { u ->
        if (u != null) { contentResolver.openOutputStream(u)?.use { it.write(pending) }; toast("File save ho gayi") }
    }
    private val opener = registerForActivityResult(ActivityResultContracts.OpenDocument()) { u ->
        if (u != null) {
            try {
                val s = contentResolver.openInputStream(u)!!.bufferedReader().readText()
                confirm("Abhi ka sab data replace ho jayega. Pakka?") {
                    try { Store.parse(s); Store.save(); refresh(); toast("Restore ho gaya") } catch (e: Exception) { toast("Backup file galat hai") }
                }
            } catch (e: Exception) { toast("File padh nahi paya") }
        }
    }

    /* ---------- helpers ---------- */
    private fun dp(v: Int) = (v * resources.displayMetrics.density).toInt()
    private fun toast(m: String) = Toast.makeText(this, m, Toast.LENGTH_SHORT).show()
    private fun rounded(c: Int, r: Int = 14) = GradientDrawable().apply { setColor(c); cornerRadius = dp(r).toFloat() }
    private fun oval(c: Int) = GradientDrawable().apply { shape = GradientDrawable.OVAL; setColor(c) }
    private fun lp(w: Int = -1, h: Int = -2) = LinearLayout.LayoutParams(w, h)
    private fun vbox() = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL }
    private fun hbox() = LinearLayout(this).apply { orientation = LinearLayout.HORIZONTAL; gravity = Gravity.CENTER_VERTICAL }
    private fun fd(t: Long) = if (t == 0L) "-" else df.format(Date(t))
    private fun tv(t: String, size: Float = 14f, bold: Boolean = false, color: Int = TXT) =
        TextView(this).apply { text = t; textSize = size; setTextColor(color); if (bold) setTypeface(null, Typeface.BOLD) }
    private fun card(pad: Int = 14) = vbox().apply {
        setPadding(dp(pad), dp(pad), dp(pad), dp(pad)); background = rounded(Color.WHITE); elevation = dp(2).toFloat()
        layoutParams = lp().apply { setMargins(0, 0, 0, dp(12)) }
    }
    private fun divider() = View(this).apply { setBackgroundColor(LINE); layoutParams = lp(-1, dp(1)) }
    private fun addRow(c: LinearLayout, v: View) { if (c.childCount > 0) c.addView(divider()); c.addView(v) }
    private fun confirm(msg: String, ok: () -> Unit) {
        AlertDialog.Builder(this).setMessage(msg).setPositiveButton("Haan") { _, _ -> ok() }.setNegativeButton("Nahi", null).show()
    }
    private fun press(v: View) {
        v.setOnTouchListener { x, e ->
            when (e.action) {
                MotionEvent.ACTION_DOWN -> x.animate().scaleX(.95f).scaleY(.95f).setDuration(90).start()
                MotionEvent.ACTION_UP, MotionEvent.ACTION_CANCEL -> x.animate().scaleX(1f).scaleY(1f).setDuration(130).start()
            }
            false
        }
    }
    private fun appear(v: View, i: Int) {
        v.alpha = 0f; v.translationY = dp(18).toFloat()
        v.animate().alpha(1f).translationY(0f).setStartDelay(minOf(i * 30L, 300L)).setDuration(240).start()
    }
    private fun countUp(t: TextView, to: Double, f: (Double) -> String) {
        val a = ValueAnimator.ofFloat(0f, 1f); a.duration = 700
        a.addUpdateListener { t.text = f(to * (it.animatedValue as Float)) }
        a.start()
    }
    private fun chip(t: String, sel: Boolean, click: () -> Unit) = tv(t, 13f, true, if (sel) Color.WHITE else SUB).apply {
        background = rounded(if (sel) BLUE else Color.WHITE, 20); setPadding(dp(16), dp(8), dp(16), dp(8))
        setOnClickListener { click() }; press(this); layoutParams = lp(-2, -2).apply { rightMargin = dp(8) }
    }
    private fun emptyState(icon: String, text: String): View {
        val b = vbox().apply { gravity = Gravity.CENTER; setPadding(0, dp(40), 0, dp(40)) }
        b.addView(tv(icon, 44f).apply { gravity = Gravity.CENTER }, lp())
        b.addView(tv(text, 14f, false, SUB).apply { gravity = Gravity.CENTER; setPadding(0, dp(8), 0, 0) }, lp())
        return b
    }
    private fun startOfDay(t: Long = System.currentTimeMillis()): Long {
        val c = Calendar.getInstance(); c.timeInMillis = t
        c.set(Calendar.HOUR_OF_DAY, 0); c.set(Calendar.MINUTE, 0); c.set(Calendar.SECOND, 0); c.set(Calendar.MILLISECOND, 0)
        return c.timeInMillis
    }
    private fun dayLabel(t: Long): String {
        val d = startOfDay(t); val td = startOfDay()
        return if (d == td) "Aaj" else if (d == td - 86400000L) "Kal" else SimpleDateFormat("dd MMM yyyy", Locale.getDefault()).format(Date(t))
    }
    @Suppress("DEPRECATION")
    private fun feedback(ok: Boolean) {
        try { tg?.startTone(if (ok) ToneGenerator.TONE_PROP_BEEP else ToneGenerator.TONE_PROP_NACK, if (ok) 150 else 300) } catch (e: Exception) {}
        try { val vb = getSystemService(Context.VIBRATOR_SERVICE) as Vibrator; vb.vibrate(if (ok) 50L else 200L) } catch (e: Exception) {}
    }
    private fun thumb(u: Uri, max: Int): Bitmap? {
        return try {
            val o = BitmapFactory.Options().apply { inJustDecodeBounds = true }
            contentResolver.openInputStream(u)?.use { BitmapFactory.decodeStream(it, null, o) }
            var s = 1
            while (o.outWidth / s > max * 2 || o.outHeight / s > max * 2) s *= 2
            val o2 = BitmapFactory.Options().apply { inSampleSize = s }
            contentResolver.openInputStream(u)?.use { BitmapFactory.decodeStream(it, null, o2) }
        } catch (e: Exception) { null }
    }

    /* ---------- lifecycle ---------- */
    override fun onCreate(b: Bundle?) {
        super.onCreate(b)
        Store.load(this)
        window.statusBarColor = BLUE
        try { tg = ToneGenerator(AudioManager.STREAM_MUSIC, 90) } catch (e: Exception) {}
        buildUi()
        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() {
                if (camV.visibility == View.VISIBLE) closeCameraAsk()
                else if (reviewV.visibility == View.VISIBLE) closeReview()
                else if (tab != 0) showTab(0)
                else finish()
            }
        })
    }

    /* ---------- UI build ---------- */
    private fun buildUi() {
        val rootF = FrameLayout(this).apply { setBackgroundColor(BG) }
        val col = vbox()
        rootF.addView(col, FrameLayout.LayoutParams(-1, -1))
        val content = FrameLayout(this)
        col.addView(content, lp(-1, 0).apply { weight = 1f })

        homeCol = vbox()
        homeV = ScrollView(this).apply { addView(homeCol); isVerticalScrollBarEnabled = false }

        stockV = vbox().apply { setPadding(dp(14), dp(14), dp(14), 0) }
        val search = EditText(this).apply {
            hint = "🔍  Roll / gauge / width search"; isSingleLine = true; textSize = 15f
            setPadding(dp(16), dp(12), dp(16), dp(12)); background = rounded(Color.WHITE, 14); elevation = dp(1).toFloat()
            addTextChangedListener(object : TextWatcher {
                override fun afterTextChanged(s: Editable?) { query = s.toString().trim().uppercase(); stockLimit = 60; renderStock() }
                override fun beforeTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
                override fun onTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
            })
        }
        chipRow = hbox().apply { setPadding(0, dp(10), 0, dp(10)) }
        stockList = vbox().apply { setPadding(0, 0, 0, dp(100)) }
        stockV.addView(search, lp()); stockV.addView(chipRow, lp())
        stockV.addView(ScrollView(this).apply { addView(stockList); isVerticalScrollBarEnabled = false }, lp(-1, 0).apply { weight = 1f })

        histV = vbox().apply { setPadding(dp(14), dp(14), dp(14), 0) }
        histChips = hbox().apply { setPadding(0, 0, 0, dp(10)) }
        histList = vbox().apply { setPadding(0, 0, 0, dp(100)) }
        histV.addView(histChips, lp())
        histV.addView(ScrollView(this).apply { addView(histList); isVerticalScrollBarEnabled = false }, lp(-1, 0).apply { weight = 1f })

        moreCol = vbox().apply { setPadding(dp(14), dp(14), dp(14), dp(30)) }
        moreV = ScrollView(this).apply { addView(moreCol); isVerticalScrollBarEnabled = false }

        for (v in listOf<View>(homeV, stockV, histV, moreV)) content.addView(v, FrameLayout.LayoutParams(-1, -1))

        fab = tv("📷", 26f).apply {
            gravity = Gravity.CENTER; background = oval(BLUE); elevation = dp(8).toFloat()
            setOnClickListener { scanChooser() }; press(this)
        }
        content.addView(fab, FrameLayout.LayoutParams(dp(64), dp(64), Gravity.BOTTOM or Gravity.END).apply { setMargins(0, 0, dp(18), dp(18)) })

        val nav = hbox().apply { setBackgroundColor(Color.WHITE); elevation = dp(10).toFloat(); setPadding(dp(6), dp(6), dp(6), dp(6)) }
        navs = listOf("🏠\nHome", "📦\nStock", "🕘\nHistory", "⚙\nMore").mapIndexed { i, t ->
            TextView(this).apply { text = t; gravity = Gravity.CENTER; textSize = 12f; setPadding(0, dp(8), 0, dp(8)); setOnClickListener { showTab(i) } }
        }
        navs.forEach { nav.addView(it, lp(0, -2).apply { weight = 1f; setMargins(dp(3), 0, dp(3), 0) }) }
        col.addView(nav, lp())

        // review overlay
        reviewV = vbox().apply { setBackgroundColor(BG); visibility = View.GONE; isClickable = true }
        val rh = hbox().apply { setBackgroundColor(BLUE); setPadding(dp(8), dp(12), dp(16), dp(12)) }
        rh.addView(tv("✕", 20f, true, Color.WHITE).apply { setPadding(dp(14), dp(6), dp(14), dp(6)); setOnClickListener { closeReview() } })
        val tb = vbox()
        reviewTitle = tv("", 17f, true, Color.WHITE); reviewSub = tv("", 12f, false, 0xCCFFFFFF.toInt())
        tb.addView(reviewTitle); tb.addView(reviewSub)
        rh.addView(tb)
        reviewList = vbox().apply { setPadding(dp(14), dp(14), dp(14), dp(14)) }
        val bb = vbox().apply { setBackgroundColor(Color.WHITE); elevation = dp(10).toFloat(); setPadding(dp(14), dp(10), dp(14), dp(10)) }
        val more = tv("＋ Aur scan karo", 14f, true, BLUE).apply { gravity = Gravity.CENTER; setPadding(0, dp(8), 0, dp(10)); setOnClickListener { startScan(scanMode) } }
        confirmBtn = tv("", 16f, true, Color.WHITE).apply { gravity = Gravity.CENTER; setPadding(0, dp(15), 0, dp(15)); setOnClickListener { confirmReview() }; press(this) }
        bb.addView(more, lp()); bb.addView(confirmBtn, lp())
        reviewV.addView(rh, lp())
        reviewV.addView(ScrollView(this).apply { addView(reviewList) }, lp(-1, 0).apply { weight = 1f })
        reviewV.addView(bb, lp())
        rootF.addView(reviewV, FrameLayout.LayoutParams(-1, -1))

        buildCamera(rootF)

        // loading overlay
        loadingV = FrameLayout(this).apply { setBackgroundColor(0xCC0B3A6B.toInt()); visibility = View.GONE; isClickable = true }
        val lb = vbox().apply { gravity = Gravity.CENTER }
        lb.addView(ProgressBar(this))
        loadingTv = tv("", 15f, true, Color.WHITE).apply { gravity = Gravity.CENTER; setPadding(0, dp(14), 0, 0) }
        lb.addView(loadingTv, lp())
        loadingV.addView(lb, FrameLayout.LayoutParams(-1, -2, Gravity.CENTER))
        rootF.addView(loadingV, FrameLayout.LayoutParams(-1, -1))

        setContentView(rootF)
        showTab(0)
    }

    private fun showTab(i: Int) {
        tab = i
        val all = listOf<View>(homeV, stockV, histV, moreV)
        all.forEachIndexed { n, v -> v.visibility = if (n == i) View.VISIBLE else View.GONE }
        navs.forEachIndexed { n, t ->
            t.setTextColor(if (n == i) BLUE else SUB)
            t.setTypeface(null, if (n == i) Typeface.BOLD else Typeface.NORMAL)
            t.background = if (n == i) rounded(0xFFE6EEF8.toInt(), 12) else null
        }
        val v = all[i]; v.alpha = 0f; v.animate().alpha(1f).setDuration(180).start()
        fab.visibility = if (i == 3) View.GONE else View.VISIBLE
        refresh()
    }
    private fun refresh() {
        when (tab) { 0 -> renderHome(); 1 -> renderStock(); 2 -> renderHist(); 3 -> renderMore() }
    }

    /* ---------- CAMERA SCREEN ---------- */
    private fun guideBg(c: Int) = GradientDrawable().apply { setColor(Color.TRANSPARENT); setStroke(dp(3), c); cornerRadius = dp(18).toFloat() }

    private fun buildCamera(root: FrameLayout) {
        camV = FrameLayout(this).apply { setBackgroundColor(Color.BLACK); visibility = View.GONE; isClickable = true }
        pv = PreviewView(this).apply { scaleType = PreviewView.ScaleType.FILL_CENTER }
        camV.addView(pv, FrameLayout.LayoutParams(-1, -1))
        val gw = (resources.displayMetrics.widthPixels * 0.9f).toInt()
        guide = View(this).apply { background = guideBg(Color.WHITE) }
        camV.addView(guide, FrameLayout.LayoutParams(gw, (gw * 0.7f).toInt(), Gravity.CENTER))
        flashV = View(this).apply { setBackgroundColor(Color.WHITE); alpha = 0f }
        camV.addView(flashV, FrameLayout.LayoutParams(-1, -1))

        val top = hbox().apply { setBackgroundColor(0x99000000.toInt()); setPadding(dp(8), dp(10), dp(12), dp(10)) }
        top.addView(tv("✕", 22f, true, Color.WHITE).apply { setPadding(dp(12), dp(6), dp(12), dp(6)); setOnClickListener { closeCameraAsk() } })
        camTitle = tv("", 17f, true, Color.WHITE)
        top.addView(camTitle, lp(0, -2).apply { weight = 1f })
        torchB = tv("🔦", 20f).apply { alpha = 0.6f; setPadding(dp(10), dp(4), dp(10), dp(4)); setOnClickListener { toggleTorch() } }
        autoB = tv("AUTO", 12f, true, Color.WHITE).apply { setPadding(dp(12), dp(6), dp(12), dp(6)); setOnClickListener { autoOn = !autoOn; styleAuto() } }
        top.addView(torchB); top.addView(autoB)
        camV.addView(top, FrameLayout.LayoutParams(-1, -2, Gravity.TOP))

        camHint = tv("", 14f, true, Color.WHITE).apply { gravity = Gravity.CENTER; setPadding(dp(14), dp(8), dp(14), dp(8)); background = rounded(0x99000000.toInt(), 20) }
        camV.addView(camHint, FrameLayout.LayoutParams(-2, -2, Gravity.TOP or Gravity.CENTER_HORIZONTAL).apply { topMargin = dp(84) })

        val bot = vbox().apply { setBackgroundColor(0x99000000.toInt()); setPadding(dp(16), dp(10), dp(16), dp(18)) }
        camInfo = tv("", 13f, true, Color.WHITE).apply { gravity = Gravity.CENTER; setPadding(0, 0, 0, dp(10)) }
        bot.addView(camInfo, lp())
        val row = hbox()
        thumbB = ImageView(this).apply { scaleType = ImageView.ScaleType.CENTER_CROP; background = rounded(0x33FFFFFF, 12); clipToOutline = true }
        val left = FrameLayout(this); left.addView(thumbB, FrameLayout.LayoutParams(dp(56), dp(56), Gravity.START or Gravity.CENTER_VERTICAL))
        shutterB = FrameLayout(this)
        val ring = View(this).apply { background = GradientDrawable().apply { shape = GradientDrawable.OVAL; setColor(Color.TRANSPARENT); setStroke(dp(4), Color.WHITE) } }
        val core = View(this).apply { background = oval(Color.WHITE) }
        shutterB.addView(ring, FrameLayout.LayoutParams(dp(78), dp(78), Gravity.CENTER))
        shutterB.addView(core, FrameLayout.LayoutParams(dp(60), dp(60), Gravity.CENTER))
        shutterB.setOnClickListener { capture(false) }; press(shutterB)
        val mid = FrameLayout(this); mid.addView(shutterB, FrameLayout.LayoutParams(dp(84), dp(84), Gravity.CENTER))
        doneB = tv("DONE ✓", 15f, true, Color.WHITE).apply {
            background = rounded(GREEN, 22); setPadding(dp(18), dp(12), dp(18), dp(12)); visibility = View.INVISIBLE; setOnClickListener { finishCamera() }
        }
        val right = FrameLayout(this); right.addView(doneB, FrameLayout.LayoutParams(-2, -2, Gravity.END or Gravity.CENTER_VERTICAL))
        row.addView(left, lp(0, dp(84)).apply { weight = 1f })
        row.addView(mid, lp(0, dp(84)).apply { weight = 1f })
        row.addView(right, lp(0, dp(84)).apply { weight = 1f })
        bot.addView(row, lp())
        camV.addView(bot, FrameLayout.LayoutParams(-1, -2, Gravity.BOTTOM))
        root.addView(camV, FrameLayout.LayoutParams(-1, -1))
    }

    private fun styleAuto() {
        autoB.text = if (autoOn) "AUTO ON" else "AUTO OFF"
        autoB.background = rounded(if (autoOn) GREEN else 0x55FFFFFF, 14)
    }
    private fun camSay(m: String, good: Boolean) { camHint.text = m; guide.background = guideBg(if (good) GREEN else Color.WHITE) }
    private fun flash() { flashV.alpha = 0.75f; flashV.animate().alpha(0f).setDuration(200).start() }
    private fun toggleTorch() {
        val c = camera ?: return
        torchOn = !torchOn; c.cameraControl.enableTorch(torchOn); torchB.alpha = if (torchOn) 1f else 0.6f
    }

    private fun startScan(m: String) {
        scanMode = m
        if (ContextCompat.checkSelfPermission(this, Manifest.permission.CAMERA) == PackageManager.PERMISSION_GRANTED) openCamera()
        else camPerm.launch(Manifest.permission.CAMERA)
    }

    private fun openCamera() {
        camBatch.clear(); capturing = false; camBusy = false; stableCount = 0; torchOn = false; torchB.alpha = 0.6f
        camTitle.text = if (scanMode == "IN") "Scan IN  ⬇" else "Scan OUT  ⬆"
        styleAuto(); camSay("Sticker ko frame ke andar rakho", false)
        camInfo.text = ""; doneB.visibility = View.INVISIBLE; thumbB.setImageDrawable(null)
        camV.alpha = 0f; camV.visibility = View.VISIBLE; camV.animate().alpha(1f).setDuration(200).start()
        val fut = ProcessCameraProvider.getInstance(this)
        fut.addListener({
            try {
                val prov = fut.get(); provider = prov
                val pre = Preview.Builder().build().also { it.setSurfaceProvider(pv.surfaceProvider) }
                val ic = ImageCapture.Builder().setCaptureMode(ImageCapture.CAPTURE_MODE_MINIMIZE_LATENCY).build()
                val an = ImageAnalysis.Builder().setTargetResolution(Size(960, 1280))
                    .setBackpressureStrategy(ImageAnalysis.STRATEGY_KEEP_ONLY_LATEST).build()
                an.setAnalyzer(analysisExec) { px -> analyzeFrame(px) }
                prov.unbindAll()
                try {
                    camera = prov.bindToLifecycle(this, CameraSelector.DEFAULT_BACK_CAMERA, pre, ic, an)
                } catch (e: Exception) {
                    prov.unbindAll()
                    camera = prov.bindToLifecycle(this, CameraSelector.DEFAULT_BACK_CAMERA, pre, ic)
                    autoOn = false; styleAuto(); toast("Is phone mein AUTO off hai, shutter dabao")
                }
                imageCapture = ic; camActive = true
                pv.setOnTouchListener { v, e ->
                    if (e.action == MotionEvent.ACTION_UP) {
                        val c = camera
                        if (c != null) {
                            val p = pv.meteringPointFactory.createPoint(e.x, e.y)
                            c.cameraControl.startFocusAndMetering(FocusMeteringAction.Builder(p).build())
                        }
                        v.performClick()
                    }
                    true
                }
            } catch (e: Exception) { toast("Camera start nahi hua"); closeCamera() }
        }, ContextCompat.getMainExecutor(this))
    }

    private fun closeCamera() {
        camActive = false
        try { provider?.unbindAll() } catch (e: Exception) {}
        camera = null; imageCapture = null
        camV.visibility = View.GONE
    }
    private fun closeCameraAsk() {
        if (camBatch.isEmpty()) closeCamera()
        else confirm("${camBatch.size} scan discard kar dun?") { camBatch.clear(); closeCamera() }
    }
    private fun finishCamera() {
        if (camBatch.isEmpty()) { toast("Pehle koi sticker scan karo"); return }
        val items = ArrayList(camBatch)
        closeCamera(); openReview(items)
    }

    @androidx.annotation.OptIn(ExperimentalGetImage::class)
    private fun analyzeFrame(px: ImageProxy) {
        val media = px.image
        val now = System.currentTimeMillis()
        if (media == null || !camActive || !autoOn || capturing || camBusy || now - lastFrameAt < 350) { px.close(); return }
        lastFrameAt = now; camBusy = true
        val img = InputImage.fromMediaImage(media, px.imageInfo.rotationDegrees)
        recog.process(img).addOnCompleteListener { rt ->
            try {
                if (rt.isSuccessful) {
                    val t = rt.result.text
                    onDetect(F.count { LB[it]!!.containsMatchIn(t) })
                }
            } catch (e: Exception) {}
            camBusy = false; px.close()
        }
    }
    private fun onDetect(hits: Int) {
        if (!camActive || capturing) return
        if (hits >= 3) {
            stableCount++
            camSay("Sticker mila ✔ haath sthir rakho", true)
            val now = System.currentTimeMillis()
            if (stableCount >= 2 && now - lastAutoAt > 2500) { lastAutoAt = now; stableCount = 0; capture(true) }
        } else {
            stableCount = 0
            camSay("Sticker ko frame ke andar rakho", false)
        }
    }

    private fun capture(auto: Boolean) {
        val ic = imageCapture ?: return
        if (capturing) return
        capturing = true; flash()
        ic.takePicture(camExec, object : ImageCapture.OnImageCapturedCallback() {
            override fun onCaptureSuccess(image: ImageProxy) {
                var bmp: Bitmap? = null
                try {
                    val rot = image.imageInfo.rotationDegrees
                    var b = image.toBitmap()
                    if (rot != 0) { val m = Matrix(); m.postRotate(rot.toFloat()); b = Bitmap.createBitmap(b, 0, 0, b.width, b.height, m, true) }
                    val s = minOf(1f, 1800f / maxOf(b.width, b.height))
                    if (s < 1f) b = Bitmap.createScaledBitmap(b, (b.width * s).toInt(), (b.height * s).toInt(), true)
                    bmp = b
                } catch (e: Exception) {
                } finally { image.close() }
                val out = bmp
                runOnUiThread {
                    if (out == null) { capturing = false; toast("Capture fail, dobara try karo") }
                    else ocrBitmap(out) { si -> capturing = false; addCaptured(si, auto) }
                }
            }
            override fun onError(e: ImageCaptureException) { runOnUiThread { capturing = false; toast("Capture fail, dobara try karo") } }
        })
    }

    private fun addCaptured(si: ScanItem, auto: Boolean) {
        evalItem(si)
        val k = si.key
        if (!k.isNullOrEmpty() && camBatch.any { it.key == k }) {
            lastAutoAt = System.currentTimeMillis() + 2000
            camSay("Ye roll pehle scan ho chuka ($k). Agla sticker lao", false)
            if (!auto) feedback(false)
            return
        }
        if (auto && k.isNullOrEmpty() && (si.f["roll"] ?: "").isEmpty()) {
            camSay("Sticker clear nahi padha, thoda paas ya sthir rakho", false)
            return
        }
        camBatch.add(si); feedback(true)
        thumbB.setImageBitmap(si.bmp)
        doneB.text = "DONE (${camBatch.size}) ✓"; doneB.visibility = View.VISIBLE
        camInfo.setTextColor(if (si.state == 0) 0xFF86EFAC.toInt() else 0xFFFCD34D.toInt())
        camInfo.text = "${si.key ?: (si.f["roll"] ?: "?")}  —  ${si.msg}"
        camSay("✔ Scan hua! Agla sticker dikhao ya DONE dabao", true)
    }

    /* ---------- OCR ---------- */
    private fun ocrBitmap(bmp: Bitmap, cb: (ScanItem) -> Unit) {
        val img = InputImage.fromBitmap(bmp, 0)
        var bc = ""
        var tx: Text? = null
        var pend = 2
        fun fin() {
            pend--
            if (pend > 0) return
            var text = ""
            var f: Map<String, String> = norm(emptyMap())
            val t = tx
            if (t != null) { text = t.text; f = extract(t) }
            val mf = f.toMutableMap()
            val bcc = bc.uppercase().replace(Regex("[^A-Z0-9\\-/]"), "")
            if (bcc.isNotEmpty() && mf["roll"].isNullOrEmpty()) mf["roll"] = bcc
            val th = Bitmap.createScaledBitmap(bmp, 240, (240f * bmp.height / bmp.width).toInt().coerceAtLeast(1), true)
            val bo = ByteArrayOutputStream()
            bmp.compress(Bitmap.CompressFormat.JPEG, 70, bo)
            cb(ScanItem(th, bo.toByteArray(), mf, text, bcc))
        }
        barc.process(img).addOnCompleteListener { t ->
            if (t.isSuccessful) bc = t.result?.firstOrNull()?.rawValue ?: ""
            fin()
        }
        recog.process(img).addOnCompleteListener { t ->
            if (t.isSuccessful) tx = t.result
            fin()
        }
    }

    /* ---------- HOME ---------- */
    private fun actionBtn(icon: String, text: String, c: Int, click: () -> Unit): View {
        val b = vbox().apply { gravity = Gravity.CENTER; background = rounded(c, 16); setPadding(0, dp(16), 0, dp(16)); elevation = dp(3).toFloat(); setOnClickListener { click() } }
        b.addView(tv(icon, 24f, true, Color.WHITE).apply { gravity = Gravity.CENTER }, lp())
        b.addView(tv(text, 14f, true, Color.WHITE).apply { gravity = Gravity.CENTER }, lp())
        press(b); return b
    }
    private fun kpi(label: String, value: String, c: Int): View {
        val k = card(12).apply { layoutParams = lp(0, -2).apply { weight = 1f; setMargins(dp(4), 0, dp(4), dp(12)) } }
        k.addView(tv(value, 22f, true, c)); k.addView(tv(label, 11f, false, SUB)); return k
    }
    private fun logRow(l: Entry): View {
        val r = hbox().apply { setPadding(0, dp(9), 0, dp(9)); setOnClickListener { rollDialog(l.roll) } }
        r.addView(tv(if (l.type == "IN") "↓" else "↑", 18f, true, Color.WHITE).apply { gravity = Gravity.CENTER; background = oval(if (l.type == "IN") GREEN else ORANGE) }, lp(dp(38), dp(38)).apply { rightMargin = dp(12) })
        val mid = vbox(); mid.addView(tv(l.roll, 15f, true)); mid.addView(tv("${l.gauge} | ${l.width}", 12f, false, SUB))
        r.addView(mid, lp(0, -2).apply { weight = 1f })
        val right = vbox().apply { gravity = Gravity.END }
        right.addView(tv("${numStr(l.nw)} kg", 14f, true)); right.addView(tv(fd(l.t), 11f, false, SUB))
        r.addView(right); return r
    }
    private fun renderHome() {
        homeCol.removeAllViews()
        val ins = Store.rolls.values.filter { it.status == "IN" }
        val kg = ins.sumOf { it.nw }; val mtr = ins.sumOf { it.len }
        val t0 = startOfDay()
        val inT = Store.logs.count { it.type == "IN" && it.t >= t0 }
        val outT = Store.logs.count { it.type == "OUT" && it.t >= t0 }
        val hero = vbox().apply {
            background = GradientDrawable(GradientDrawable.Orientation.TL_BR, intArrayOf(BLUE, BLUE2)).apply {
                val r = dp(28).toFloat(); cornerRadii = floatArrayOf(0f, 0f, 0f, 0f, r, r, r, r)
            }
            setPadding(dp(20), dp(22), dp(20), dp(26))
        }
        hero.addView(tv("NOVACOAT", 12f, true, 0xB3FFFFFF.toInt()))
        hero.addView(tv("Roll Stock Manager", 22f, true, Color.WHITE))
        val big = tv("0 kg", 36f, true, Color.WHITE).apply { setPadding(0, dp(18), 0, 0) }
        hero.addView(big)
        hero.addView(tv("${ins.size} rolls stock mein  ·  ${mtr.toInt()} mtr", 13f, false, 0xCCFFFFFF.toInt()))
        homeCol.addView(hero, lp())
        countUp(big, kg) { "${it.toInt()} kg" }

        val body = vbox().apply { setPadding(dp(14), dp(16), dp(14), dp(100)) }
        homeCol.addView(body, lp())
        val act = hbox()
        act.addView(actionBtn("⬇", "SCAN IN", GREEN) { startScan("IN") }, lp(0, -2).apply { weight = 1f; rightMargin = dp(6) })
        act.addView(actionBtn("⬆", "SCAN OUT", ORANGE) { startScan("OUT") }, lp(0, -2).apply { weight = 1f; leftMargin = dp(6) })
        body.addView(act, lp().apply { bottomMargin = dp(14) })

        val xc = card(8); xc.addView(action("📊", "Excel Report", "Stock + IN/OUT ki Excel file banao aur bhejo") { reportDialog() })
        body.addView(xc, lp())

        val kr = hbox().apply { weightSum = 3f }
        kr.addView(kpi("Aaj IN", inT.toString(), GREEN)); kr.addView(kpi("Aaj OUT", outT.toString(), ORANGE))
        kr.addView(kpi("Gauge types", ins.map { it.gauge + it.width }.toSet().size.toString(), BLUE))
        body.addView(kr, lp())

        if (ins.isNotEmpty()) {
            val gc = card(); gc.addView(tv("Stock by Gauge (kg)", 15f, true).apply { setPadding(0, 0, 0, dp(8)) })
            val g = ins.groupBy { it.gauge }.map { Pair(it.key, it.value.sumOf { r -> r.nw }) }.sortedByDescending { it.second }.take(6)
            val mx = g[0].second
            for ((k, v) in g) {
                val row = hbox().apply { setPadding(0, dp(5), 0, dp(5)) }
                row.addView(tv(k, 12f, true, SUB), lp(dp(84), -2))
                val bar = LinearLayout(this).apply { weightSum = 1f }
                val fr = maxOf((v / mx).toFloat(), 0.04f)
                bar.addView(View(this).apply { background = rounded(BLUE2, 5) }, LinearLayout.LayoutParams(0, dp(10), fr))
                row.addView(bar, lp(0, -2).apply { weight = 1f })
                row.addView(tv(" ${v.toInt()}", 12f, true).apply { setPadding(dp(8), 0, 0, 0) })
                gc.addView(row)
            }
            body.addView(gc, lp())
        }

        val rc = card()
        val hd = hbox()
        hd.addView(tv("Recent Activity", 15f, true), lp(0, -2).apply { weight = 1f })
        hd.addView(tv("Sab ›", 13f, true, BLUE).apply { setOnClickListener { showTab(2) } })
        rc.addView(hd, lp())
        if (Store.logs.isEmpty()) rc.addView(emptyState("📦", "Abhi koi entry nahi.\nNeeche 📷 se pehla roll scan karo"))
        else Store.logs.take(6).forEach { addRow(rc, logRow(it)) }
        body.addView(rc, lp())
        for (i in 0 until body.childCount) appear(body.getChildAt(i), i)
    }

    /* ---------- STOCK ---------- */
    private fun rollRow(r: Roll): View {
        val row = hbox().apply { setPadding(0, dp(10), 0, dp(10)); setOnClickListener { rollDialog(r.roll) } }
        val mid = vbox()
        val top = hbox()
        top.addView(tv(r.roll, 15f, true))
        top.addView(tv(r.status, 10f, true, if (r.status == "IN") GREEN else ORANGE).apply {
            setPadding(dp(8), dp(2), dp(8), dp(2)); background = rounded(((if (r.status == "IN") GREEN else ORANGE) and 0xFFFFFF) or 0x22000000, 8)
        }, lp(-2, -2).apply { leftMargin = dp(8) })
        mid.addView(top); mid.addView(tv("${r.gauge} | ${r.width}", 12f, false, SUB))
        row.addView(mid, lp(0, -2).apply { weight = 1f })
        val right = vbox().apply { gravity = Gravity.END }
        right.addView(tv("${numStr(r.nw)} kg", 14f, true))
        right.addView(tv("${numStr(r.len)} m · ${fd(if (r.status == "OUT") r.outAt else r.inAt)}", 11f, false, SUB))
        row.addView(right); return row
    }
    private fun renderStock() {
        chipRow.removeAllViews()
        listOf("IN" to "Stock (IN)", "OUT" to "Nikle (OUT)", "" to "Sab").forEach { (k, l) ->
            chipRow.addView(chip(l, stockFilter == k) { stockFilter = k; stockLimit = 60; renderStock() })
        }
        stockList.removeAllViews()
        val a = Store.rolls.values.filter {
            (stockFilter == "" || it.status == stockFilter) && (query.isEmpty() || (it.roll + " " + it.gauge + " " + it.width).uppercase().contains(query))
        }
        val sc = card()
        sc.addView(tv("${a.size} rolls", 18f, true))
        sc.addView(tv("${fmt(a.sumOf { it.nw })} kg  ·  ${a.sumOf { it.len }.toInt()} mtr", 13f, false, SUB))
        stockList.addView(sc); appear(sc, 0)
        if (a.isEmpty()) { stockList.addView(emptyState("📦", "Koi roll nahi mila")); return }
        if (stockFilter == "IN") {
            var idx = 1
            for ((k, v) in a.groupBy { it.gauge + " | " + it.width }.toSortedMap()) {
                val c = card(0)
                val head = hbox().apply { setPadding(dp(14), dp(14), dp(14), dp(14)) }
                val left = vbox(); left.addView(tv(k, 15f, true, BLUE)); left.addView(tv("${v.size} rolls", 12f, false, SUB))
                head.addView(left, lp(0, -2).apply { weight = 1f })
                head.addView(tv("${fmt(v.sumOf { it.nw })} kg", 14f, true))
                val arrow = tv(if (k in expanded) "  ▴" else "  ▾", 14f, true, SUB); head.addView(arrow)
                val bodyV = vbox().apply { setPadding(dp(14), 0, dp(14), dp(6)) }
                fun fill() { if (bodyV.childCount == 0) v.sortedBy { it.inAt }.forEach { addRow(bodyV, rollRow(it)) } }
                if (k in expanded) fill() else bodyV.visibility = View.GONE
                head.setOnClickListener {
                    if (k in expanded) { expanded.remove(k); bodyV.visibility = View.GONE; arrow.text = "  ▾" }
                    else { expanded.add(k); fill(); bodyV.visibility = View.VISIBLE; arrow.text = "  ▴" }
                }
                press(head)
                c.addView(head, lp()); c.addView(bodyV, lp())
                stockList.addView(c); appear(c, idx++)
            }
        } else {
            val c = card(10)
            a.sortedByDescending { if (it.status == "OUT") it.outAt else it.inAt }.take(stockLimit).forEach { addRow(c, rollRow(it)) }
            stockList.addView(c)
            if (a.size > stockLimit) stockList.addView(chip("Aur dikhao (${a.size - stockLimit})", true) { stockLimit += 60; renderStock() })
        }
    }

    /* ---------- HISTORY ---------- */
    private fun renderHist() {
        histChips.removeAllViews()
        listOf("" to "Sab", "IN" to "IN", "OUT" to "OUT").forEach { (k, l) ->
            histChips.addView(chip(l, histFilter == k) { histFilter = k; histLimit = 60; renderHist() })
        }
        histList.removeAllViews()
        val a = Store.logs.filter { histFilter == "" || it.type == histFilter }
        if (a.isEmpty()) { histList.addView(emptyState("🕘", "Abhi koi history nahi")); return }
        var last = -1L; var cur: LinearLayout? = null
        for (l in a.take(histLimit)) {
            val d = startOfDay(l.t)
            if (d != last) {
                last = d
                histList.addView(tv(dayLabel(l.t), 13f, true, SUB).apply { setPadding(dp(4), dp(10), 0, dp(6)) })
                val cc = card(8); histList.addView(cc); cur = cc
            }
            cur?.let { addRow(it, logRow(l)) }
        }
        if (a.size > histLimit) histList.addView(chip("Aur dikhao (${a.size - histLimit})", true) { histLimit += 60; renderHist() })
    }

    /* ---------- MORE ---------- */
    private fun action(icon: String, title: String, sub: String, click: () -> Unit): View {
        val r = hbox().apply { setPadding(0, dp(12), 0, dp(12)); setOnClickListener { click() } }
        r.addView(tv(icon, 22f), lp(dp(40), -2))
        val m = vbox(); m.addView(tv(title, 15f, true)); m.addView(tv(sub, 12f, false, SUB))
        r.addView(m, lp(0, -2).apply { weight = 1f }); r.addView(tv("›", 22f, false, SUB))
        press(r); return r
    }
    private fun renderMore() {
        moreCol.removeAllViews()
        moreCol.addView(tv("More", 22f, true).apply { setPadding(dp(4), 0, 0, dp(12)) })
        val c0 = card()
        addRow(c0, action("📊", "Excel Report (.xlsx)", "Summary + Stock + Movement, Share ya Save") { reportDialog() })
        moreCol.addView(c0)
        val c1 = card()
        addRow(c1, action("📄", "Stock CSV export", "Abhi ka stock") { exportStock() })
        addRow(c1, action("🧾", "History CSV export", "Saari IN/OUT entries") { exportHist() })
        moreCol.addView(c1)
        val c2 = card()
        addRow(c2, action("💾", "Backup lo", "Poora data file mein save karo") {
            pending = Store.dump().toByteArray(); saver.launch("nc_backup_" + SimpleDateFormat("yyyyMMdd", Locale.US).format(Date()) + ".json")
        })
        addRow(c2, action("♻", "Restore karo", "Backup file se data wapas lao") { opener.launch(arrayOf("*/*")) })
        addRow(c2, action("↩", "Last entry undo", "Aakhri IN/OUT wapas lo") { undo() })
        moreCol.addView(c2)
        val c3 = card()
        addRow(c3, action("🗑", "Sab data delete", "Stock aur history dono hat jayenge") {
            confirm("SAB data (stock + history) delete ho jayega. Pakka?") { Store.rolls.clear(); Store.logs.clear(); Store.save(); refresh(); toast("Sab delete ho gaya") }
        })
        moreCol.addView(c3)
        moreCol.addView(tv("NC Stock v3.0  ·  Data sirf is phone mein save hota hai, isliye backup lete rehna.", 12f, false, SUB).apply { setPadding(dp(4), dp(6), dp(4), 0) })
        for (i in 0 until moreCol.childCount) appear(moreCol.getChildAt(i), i)
    }

    /* ---------- EXCEL REPORT ---------- */
    private fun reportDialog() {
        val labels = listOf("Aaj", "Pichhle 7 din", "Is mahine", "Sab (poori history)")
        AlertDialog.Builder(this).setTitle("Report kis period ki?")
            .setItems(arrayOf("📅  Aaj", "🗓  Pichhle 7 din", "📆  Is mahine", "📚  Sab (poori history)")) { _, w ->
                val td = startOfDay()
                val c = Calendar.getInstance(); c.set(Calendar.DAY_OF_MONTH, 1)
                val from = when (w) { 0 -> td; 1 -> td - 6 * 86400000L; 2 -> startOfDay(c.timeInMillis); else -> 0L }
                makeReport(from, labels[w])
            }.show()
    }
    private fun makeReport(from: Long, label: String) {
        val bytes = try { Xl.build(reportSheets(from, label)) } catch (e: Exception) { toast("Report nahi ban payi"); return }
        val name = "NC_Stock_Report_" + SimpleDateFormat("yyyyMMdd_HHmm", Locale.US).format(Date()) + ".xlsx"
        AlertDialog.Builder(this).setTitle("Report ready ✔")
            .setItems(arrayOf("📤  Share (WhatsApp / Email / Drive)", "💾  Phone mein save karo")) { _, w ->
                if (w == 0) shareXlsx(bytes, name) else { pending = bytes; saver.launch(name) }
            }.show()
    }
    private fun shareXlsx(bytes: ByteArray, name: String) {
        try {
            val dir = File(cacheDir, "reports"); dir.mkdirs()
            val f = File(dir, name); f.writeBytes(bytes)
            val uri = FileProvider.getUriForFile(this, "$packageName.fileprovider", f)
            val i = Intent(Intent.ACTION_SEND).apply {
                type = XLSX; putExtra(Intent.EXTRA_STREAM, uri); addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
            }
            startActivity(Intent.createChooser(i, "Excel report bhejo"))
        } catch (e: Exception) { toast("Share nahi ho paya, Save option try karo") }
    }
    private fun reportSheets(from: Long, label: String): List<Xl.Sheet> {
        val ins = Store.rolls.values.filter { it.status == "IN" }.sortedWith(compareBy({ it.gauge }, { it.width }, { it.inAt }))
        val mv = Store.logs.filter { it.t >= from }
        val netT = r1(ins.sumOf { it.nw }); val grT = r1(ins.sumOf { it.gw }); val lenT = r1(ins.sumOf { it.len })

        val sm = Xl.Sheet("Summary", listOf(28, 16, 12, 14, 14))
        sm.add(2, "NOVACOAT - Roll Stock Report")
        sm.add(0, "Period", label)
        sm.add(0, "Generated", fd(System.currentTimeMillis()))
        sm.add(0)
        sm.add(1, "Current Stock", "Value")
        sm.add(0, "Rolls in stock", ins.size)
        sm.add(0, "Net weight (kg)", netT)
        sm.add(0, "Gross weight (kg)", grT)
        sm.add(0, "Total length (mtr)", lenT)
        sm.add(0)
        sm.add(1, "Gauge", "Width", "Rolls", "Net Kg", "Meters")
        ins.groupBy { it.gauge + "|" + it.width }.forEach { (_, v) ->
            sm.add(0, v[0].gauge, v[0].width, v.size, r1(v.sumOf { it.nw }), r1(v.sumOf { it.len }))
        }
        sm.add(1, "TOTAL", "", ins.size, netT, lenT)
        sm.add(0)
        val inn = mv.filter { it.type == "IN" }; val outt = mv.filter { it.type == "OUT" }
        sm.add(1, "Movement ($label)", "Rolls", "Net Kg")
        sm.add(0, "Stock IN", inn.size, r1(inn.sumOf { it.nw }))
        sm.add(0, "Stock OUT", outt.size, r1(outt.sumOf { it.nw }))

        val st = Xl.Sheet("Stock", listOf(6, 18, 14, 14, 14, 12, 12, 18, 10))
        st.add(1, "Sr", "Roll No", "Gauge", "Width", "Length (Mtr)", "Gross Kg", "Net Kg", "IN Date", "Age (days)")
        val now = System.currentTimeMillis()
        ins.forEachIndexed { i, r -> st.add(0, i + 1, r.roll, r.gauge, r.width, r.len, r.gw, r.nw, fd(r.inAt), ((now - r.inAt) / 86400000L).toInt()) }

        val mo = Xl.Sheet("Movement", listOf(18, 8, 18, 14, 14, 12))
        mo.add(1, "Date", "Type", "Roll No", "Gauge", "Width", "Net Kg")
        mv.forEach { mo.add(0, fd(it.t), it.type, it.roll, it.gauge, it.width, it.nw) }
        return listOf(sm, st, mo)
    }

    /* ---------- DOCUMENT SCANNER (backup option) ---------- */
    private fun scanChooser() {
        AlertDialog.Builder(this).setTitle("Kya karna hai?")
            .setItems(arrayOf("⬇  Scan IN (naya roll)", "⬆  Scan OUT (roll nikalna)", "📄  Document Scanner IN (crop ke saath)",
                "📄  Document Scanner OUT", "✏  Manual IN", "✏  Manual OUT")) { _, w ->
                when (w) { 0 -> startScan("IN"); 1 -> startScan("OUT"); 2 -> startDocScan("IN"); 3 -> startDocScan("OUT"); 4 -> manual("IN"); else -> manual("OUT") }
            }.show()
    }
    private fun startDocScan(m: String) {
        scanMode = m
        val opt = GmsDocumentScannerOptions.Builder()
            .setGalleryImportAllowed(false).setPageLimit(20)
            .setResultFormats(GmsDocumentScannerOptions.RESULT_FORMAT_JPEG)
            .setScannerMode(GmsDocumentScannerOptions.SCANNER_MODE_BASE).build()
        GmsDocumentScanning.getClient(opt).getStartScanIntent(this)
            .addOnSuccessListener { sender -> scanLauncher.launch(IntentSenderRequest.Builder(sender).build()) }
            .addOnFailureListener { toast("Scanner start nahi hua. Internet on karo aur Google Play Services update karo") }
    }
    private fun showLoading(m: String) { loadingTv.text = m; loadingV.visibility = View.VISIBLE }
    private fun hideLoading() { loadingV.visibility = View.GONE }

    private fun processPages(uris: List<Uri>) {
        val items = ArrayList<ScanItem>()
        showLoading("Padh raha hoon 0/${uris.size}")
        fun next(i: Int) {
            if (i >= uris.size) { hideLoading(); openReview(items); return }
            val bmp = thumb(uris[i], 900)
            if (bmp == null) { next(i + 1); return }
            loadingTv.text = "Padh raha hoon ${i + 1}/${uris.size}"
            ocrBitmap(bmp) { si -> items.add(si); next(i + 1) }
        }
        next(0)
    }

    /* ---------- REVIEW ---------- */
    private fun matchOut(si: ScanItem): String? {
        val all = Store.rolls.values.toList()
        val r = si.f["roll"] ?: ""
        if (r.isNotEmpty() && Store.rolls.containsKey(r)) return r
        if (si.bc.isNotEmpty() && Store.rolls.containsKey(si.bc)) return si.bc
        val flat = si.text.uppercase().replace(Regex("[^A-Z0-9]"), "")
        val hit = all.filter { val q = it.roll.replace(Regex("[^A-Z0-9]"), ""); q.length >= 4 && flat.contains(q) }
        val hin = hit.filter { it.status == "IN" }
        if (hin.size == 1) return hin[0].roll
        if (hit.size == 1) return hit[0].roll
        if (r.length >= 5) { val cd = all.filter { it.roll.length >= 5 && lev(it.roll, r) <= 1 }; if (cd.size == 1) return cd[0].roll }
        return null
    }
    private fun missing(f: Map<String, String>): String {
        val m = ArrayList<String>()
        if ((f["roll"] ?: "").length < 3) m.add("Roll")
        if ((f["gauge"] ?: "").isEmpty()) m.add("Gauge")
        if ((f["width"] ?: "").isEmpty()) m.add("Width")
        val nw = f["nw"]?.toDoubleOrNull() ?: 0.0; val gw = f["gw"]?.toDoubleOrNull() ?: 0.0
        if (nw <= 0) m.add("Net")
        if (gw > 0 && gw < nw) m.add("Gross<Net?")
        return if (m.isEmpty()) "Check karo" else "Dekho: " + m.joinToString(", ") + " (tap karo)"
    }
    private fun evalItem(si: ScanItem) {
        if (scanMode == "IN") {
            val k = si.f["roll"] ?: ""
            si.key = k
            if (!valid(si.f)) { si.state = 1; si.msg = missing(si.f) }
            else if (Store.rolls[k]?.status == "IN") { si.state = 2; si.msg = "Pehle se stock mein hai" }
            else { si.state = 0; si.msg = "Ready ✔" }
        } else {
            val m = matchOut(si)
            si.key = m
            if (m == null) { si.state = 1; si.msg = if ((si.f["roll"] ?: "").isEmpty()) "Roll no padha nahi gaya (tap karo)" else "Stock mein nahi mila (tap karo)" }
            else if (Store.rolls[m]?.status == "OUT") { si.state = 2; si.msg = "Pehle hi OUT ho chuka" }
            else { si.state = 0; si.msg = "Ready ✔" }
        }
    }
    private fun evalAll() {
        val seen = HashSet<String>()
        for (si in reviewItems) {
            evalItem(si)
            if (si.state == 0) {
                val k = si.key ?: ""
                if (!seen.add(k)) { si.state = 2; si.msg = "Ye roll is batch mein dobara hai" }
            }
        }
    }

    private fun openReview(n: List<ScanItem>) {
        if (n.isEmpty()) { toast("Scan se kuch nahi mila"); return }
        val wasOpen = reviewV.visibility == View.VISIBLE
        if (!wasOpen) reviewItems.clear()
        reviewItems.addAll(n)
        evalAll(); renderReview()
        if (!wasOpen) {
            reviewV.visibility = View.VISIBLE
            reviewV.translationY = resources.displayMetrics.heightPixels.toFloat()
            reviewV.animate().translationY(0f).setDuration(280).start()
            fab.visibility = View.GONE
        }
    }
    private fun closeReview() {
        reviewV.animate().translationY(resources.displayMetrics.heightPixels.toFloat()).setDuration(220).withEndAction {
            reviewV.visibility = View.GONE; reviewItems.clear()
            fab.visibility = if (tab == 3) View.GONE else View.VISIBLE
        }.start()
    }
    private fun renderReview() {
        reviewList.removeAllViews()
        val ready = reviewItems.count { it.state == 0 }
        reviewTitle.text = "Scan Review – $scanMode"
        reviewSub.text = "${reviewItems.size} scan  ·  $ready ready"
        reviewItems.forEachIndexed { idx, si ->
            val c = hbox().apply {
                background = rounded(Color.WHITE); elevation = dp(2).toFloat(); setPadding(dp(12), dp(12), dp(12), dp(12))
                layoutParams = lp().apply { setMargins(0, 0, 0, dp(10)) }; setOnClickListener { editItem(si) }
            }
            val img = ImageView(this).apply {
                scaleType = ImageView.ScaleType.CENTER_CROP; background = rounded(LINE, 10); clipToOutline = true
                if (si.bmp != null) setImageBitmap(si.bmp)
                setOnClickListener { viewScan(si) }
            }
            c.addView(img, lp(dp(72), dp(72)).apply { rightMargin = dp(12) })
            val stock = if (scanMode == "OUT") si.key?.let { Store.rolls[it] } else null
            val roll = stock?.roll ?: (si.f["roll"] ?: "")
            val g = stock?.gauge ?: (si.f["gauge"] ?: ""); val w = stock?.width ?: (si.f["width"] ?: "")
            val len = stock?.let { numStr(it.len) } ?: (si.f["len"] ?: ""); val gw = stock?.let { numStr(it.gw) } ?: (si.f["gw"] ?: "")
            val nw = stock?.let { numStr(it.nw) } ?: (si.f["nw"] ?: "")
            val mid = vbox()
            mid.addView(tv(if (roll.isEmpty()) "Roll no ?" else roll, 17f, true))
            mid.addView(tv("${if (g.isEmpty()) "—" else g} | ${if (w.isEmpty()) "—" else w}", 13f, false, SUB))
            mid.addView(tv("Mtr ${if (len.isEmpty()) "—" else len}  ·  Gross ${if (gw.isEmpty()) "—" else gw}  ·  Net ${if (nw.isEmpty()) "—" else nw}", 12f, false, SUB))
            val col = if (si.state == 0) GREEN else if (si.state == 1) AMBER else RED
            mid.addView(tv(si.msg, 12f, true, col).apply {
                background = rounded((col and 0xFFFFFF) or 0x22000000, 8); setPadding(dp(8), dp(3), dp(8), dp(3))
            }, lp(-2, -2).apply { topMargin = dp(6) })
            c.addView(mid, lp(0, -2).apply { weight = 1f })
            c.addView(tv("✕", 16f, false, SUB).apply {
                setPadding(dp(10), dp(6), dp(4), dp(6))
                setOnClickListener { reviewItems.remove(si); if (reviewItems.isEmpty()) closeReview() else { evalAll(); renderReview() } }
            })
            reviewList.addView(c); appear(c, idx)
        }
        confirmBtn.text = "CONFIRM $scanMode  ($ready)"
        confirmBtn.background = rounded(if (ready == 0) 0xFF94A3B8.toInt() else if (scanMode == "IN") GREEN else ORANGE, 14)
    }
    private fun editItem(si: ScanItem) {
        form("Roll check karo", si.f, scanMode == "IN") { m ->
            si.f = norm(m).toMutableMap(); evalAll(); renderReview(); true
        }
    }
    private fun viewScan(si: ScanItem) {
        val ly = vbox().apply { setPadding(dp(16), dp(8), dp(16), dp(8)) }
        val iv = ImageView(this).apply { adjustViewBounds = true; scaleType = ImageView.ScaleType.FIT_CENTER }
        val big = si.jpg?.let { BitmapFactory.decodeByteArray(it, 0, it.size) }
        if (big != null) iv.setImageBitmap(big)
        ly.addView(iv, lp())
        ly.addView(tv("Padha hua text:", 12f, true, SUB).apply { setPadding(0, dp(10), 0, dp(4)) })
        ly.addView(tv(if (si.text.isBlank()) "(kuch nahi padha)" else si.text, 12f).apply { setTextIsSelectable(true) })
        AlertDialog.Builder(this).setView(ScrollView(this).apply { addView(ly) }).setPositiveButton("Close", null).show()
    }
    private fun confirmReview() {
        var ok = 0
        val done = ArrayList<ScanItem>()
        for (si in reviewItems) {
            if (si.state != 0) continue
            val res = if (scanMode == "IN") Store.commit("IN", si.f["roll"] ?: "", toRoll(si.f)) else Store.commit("OUT", si.key ?: "", null)
            if (res == "ok") { ok++; done.add(si) }
        }
        reviewItems.removeAll(done)
        if (ok > 0) { feedback(true); toast("$ok roll $scanMode ho gaye ✔") } else { feedback(false); toast("Kuch save nahi hua, items check karo") }
        evalAll(); refresh()
        if (reviewItems.isEmpty()) closeReview() else renderReview()
    }

    /* ---------- forms & dialogs ---------- */
    private fun rollMap(r: Roll) = mapOf("roll" to r.roll, "gauge" to r.gauge, "width" to r.width,
        "len" to numStr(r.len), "gw" to numStr(r.gw), "nw" to numStr(r.nw))

    private fun form(title: String, init: Map<String, String>?, full: Boolean, ok: (Map<String, String>) -> Boolean) {
        val ly = vbox().apply { setPadding(dp(20), dp(8), dp(20), 0) }
        val e = LinkedHashMap<String, EditText>()
        fun add(k: String, h: String, num: Boolean) {
            val x = EditText(this@MainActivity)
            x.hint = h; x.setText(init?.get(k) ?: "")
            x.inputType = if (num) InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
            else InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_CAP_CHARACTERS
            e[k] = x; ly.addView(x)
        }
        add("roll", "ROLL NO", false)
        if (full) {
            add("gauge", "GAUGE (20/MATT)", false); add("width", "WIDTH (330/13\")", false)
            add("len", "LENGTH (MTR)", true); add("gw", "GROSS KG", true); add("nw", "NET KG", true)
        }
        val d = AlertDialog.Builder(this).setTitle(title).setView(ScrollView(this).apply { addView(ly) })
            .setPositiveButton("SAVE", null).setNegativeButton("Cancel", null).create()
        d.show()
        d.getButton(AlertDialog.BUTTON_POSITIVE).setOnClickListener {
            if (ok(e.mapValues { it.value.text.toString().trim() })) d.dismiss()
        }
    }
    private fun report(res: String, roll: String, type: String): Boolean {
        when (res) {
            "ok" -> { feedback(true); toast("$roll – $type ho gaya ✔"); refresh() }
            "dup" -> toast(if (type == "IN") "Ye roll pehle se stock mein hai" else "Ye roll pehle hi OUT hai")
            else -> toast("Ye roll kabhi IN nahi hua")
        }
        return res == "ok"
    }
    private fun manual(type: String) {
        form("Manual $type", null, type == "IN") { m ->
            val d = norm(m); val r = d["roll"] ?: ""
            if (type == "OUT") {
                if (r.isEmpty()) { toast("Roll no daalo"); return@form false }
                report(Store.commit("OUT", r, null), r, "OUT")
            } else {
                if (!valid(d)) { toast("Roll, Gauge, Width, Net sahi bharo (Gross >= Net)"); return@form false }
                report(Store.commit("IN", r, toRoll(d)), r, "IN")
            }
        }
    }
    private fun rollDialog(k: String) {
        val r = Store.rolls[k] ?: return
        val msg = "Gauge: ${r.gauge}\nWidth: ${r.width}\nLength: ${numStr(r.len)} mtr\nGross / Net: ${numStr(r.gw)} / ${numStr(r.nw)} kg\nIN: ${fd(r.inAt)}" +
            (if (r.status == "OUT") "\nOUT: ${fd(r.outAt)}" else "")
        AlertDialog.Builder(this).setTitle("${r.roll} (${r.status})").setMessage(msg)
            .setPositiveButton("Edit") { _, _ -> editRoll(k) }
            .setNegativeButton("Delete") { _, _ -> confirm("${r.roll} delete karna hai?") { Store.rolls.remove(k); Store.save(); refresh() } }
            .setNeutralButton("Close", null).show()
    }
    private fun editRoll(k: String) {
        val r = Store.rolls[k] ?: return
        form("Edit Roll", rollMap(r), true) { m ->
            val d = norm(m)
            if (!valid(d)) { toast("Values sahi bharo (Gross >= Net)"); return@form false }
            val nk = d["roll"]!!
            if (nk != k && Store.rolls.containsKey(nk)) { toast("Ye roll no pehle se hai"); return@form false }
            r.roll = nk; r.gauge = d["gauge"]!!; r.width = d["width"]!!
            r.len = d["len"]?.toDoubleOrNull() ?: 0.0; r.gw = d["gw"]?.toDoubleOrNull() ?: 0.0; r.nw = d["nw"]?.toDoubleOrNull() ?: 0.0
            if (nk != k) {
                Store.rolls.remove(k); Store.rolls[nk] = r
                for (l in Store.logs) { if (l.roll == k) l.roll = nk; val p = l.prev; if (p != null && p.roll == k) p.roll = nk }
            }
            Store.save(); refresh(); toast("Update ho gaya"); true
        }
    }
    private fun undo() {
        if (Store.logs.isEmpty()) { toast("Undo ke liye kuch nahi"); return }
        val l = Store.logs[0]
        confirm("Undo: ${l.type} – ${l.roll} ?") { Store.undo(); refresh(); toast("Undo ho gaya") }
    }

    /* ---------- CSV export ---------- */
    private fun q(v: Any?) = "\"" + (v?.toString() ?: "").replace("\"", "\"\"") + "\""
    private fun exportStock() {
        val a = Store.rolls.values.filter { it.status == "IN" }
        if (a.isEmpty()) { toast("Stock khali hai"); return }
        pending = ("\uFEFFRoll,Gauge,Width,Mtr,Gross,Net,IN Date\n" +
            a.joinToString("\n") { listOf(it.roll, it.gauge, it.width, it.len, it.gw, it.nw, fd(it.inAt)).joinToString(",") { x -> q(x) } }).toByteArray()
        saver.launch("nc_stock_" + SimpleDateFormat("yyyyMMdd", Locale.US).format(Date()) + ".csv")
    }
    private fun exportHist() {
        if (Store.logs.isEmpty()) { toast("History khali hai"); return }
        pending = ("\uFEFFDate,Type,Roll,Gauge,Width,Net\n" +
            Store.logs.joinToString("\n") { listOf(fd(it.t), it.type, it.roll, it.gauge, it.width, it.nw).joinToString(",") { x -> q(x) } }).toByteArray()
        saver.launch("nc_history_" + SimpleDateFormat("yyyyMMdd", Locale.US).format(Date()) + ".csv")
    }
}
