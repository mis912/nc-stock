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
import com.google.mlkit.vision.common.InputImage
import com.google.mlkit.vision.text.Text
import com.google.mlkit.vision.text.TextRecognition
import com.google.mlkit.vision.text.latin.TextRecognizerOptions
import org.json.JSONArray
import org.json.JSONObject
import java.io.ByteArrayOutputStream
import java.io.File
import java.net.HttpURLConnection
import java.net.URL
import java.net.URLEncoder
import java.text.SimpleDateFormat
import java.util.Calendar
import java.util.Date
import java.util.Locale
import java.util.concurrent.Executors
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

/* ================= DATA ================= */
class Lot(var key: String, var product: String, var len: Double, var width: String, var nw: Double, var qty: Int) {
    fun json(): JSONObject = JSONObject().put("key", key).put("product", product).put("len", len)
        .put("width", width).put("nw", nw).put("qty", qty)
    companion object {
        fun from(o: JSONObject) = Lot(o.getString("key"), o.getString("product"), o.getDouble("len"),
            o.getString("width"), o.getDouble("nw"), o.getInt("qty"))
    }
}

class Entry(val t: Long, val type: String, var key: String, val n: Int, val product: String, val len: Double,
            val width: String, val nw: Double) {
    fun json(): JSONObject = JSONObject().put("t", t).put("type", type).put("key", key).put("n", n)
        .put("product", product).put("len", len).put("width", width).put("nw", nw)
    companion object {
        fun from(o: JSONObject) = Entry(o.getLong("t"), o.getString("type"), o.getString("key"), o.getInt("n"),
            o.getString("product"), o.getDouble("len"), o.getString("width"), o.getDouble("nw"))
    }
}

fun delta(e: Entry): Int = when (e.type) { "IN" -> e.n; "OUT" -> -e.n; else -> e.n }

class SheetLot(val key: String, val product: String, val len: Double, val width: String, val nw: Double, var qty: Int)
class LRow(val lot: Lot, val open: Int, val inn: Int, val out: Int, val close: Int)

object Store {
    lateinit var sp: SharedPreferences
    var lots = LinkedHashMap<String, Lot>()
    var logs = ArrayList<Entry>()

    var sheet: String
        get() = sp.getString("sheet", "") ?: ""
        set(v) { sp.edit().putString("sheet", v).apply() }
    var tabs: String
        get() = sp.getString("tabs", "Thermal Gloss,Thermal Matt") ?: "Thermal Gloss,Thermal Matt"
        set(v) { sp.edit().putString("tabs", v).apply() }
    var defProd: String
        get() = sp.getString("defProd", "Thermal Gloss") ?: "Thermal Gloss"
        set(v) { sp.edit().putString("defProd", v).apply() }

    fun load(c: Context) {
        sp = c.getSharedPreferences("ncbox", Context.MODE_PRIVATE)
        try { parse(sp.getString("db", "{}") ?: "{}") } catch (e: Exception) {}
    }
    fun parse(s: String) {
        val o = JSONObject(s)
        val r = LinkedHashMap<String, Lot>()
        val lo = o.optJSONObject("lots")
        if (lo != null) { val it = lo.keys(); while (it.hasNext()) { val k = it.next(); r[k] = Lot.from(lo.getJSONObject(k)) } }
        val l = ArrayList<Entry>()
        val la = o.optJSONArray("logs")
        if (la != null) for (i in 0 until la.length()) l.add(Entry.from(la.getJSONObject(i)))
        lots = r; logs = l
    }
    fun dump(): String {
        val r = JSONObject(); for ((k, v) in lots) r.put(k, v.json())
        val l = JSONArray(); for (e in logs) l.put(e.json())
        return JSONObject().put("lots", r).put("logs", l).toString()
    }
    fun save() { sp.edit().putString("db", dump()).apply() }

    fun addLog(type: String, lot: Lot, n: Int) {
        logs.add(0, Entry(System.currentTimeMillis(), type, lot.key, n, lot.product, lot.len, lot.width, lot.nw))
    }

    fun commit(type: String, key: String, n: Int, t: Lot?): String {
        if (n <= 0) return "bad"
        val lot: Lot = lots[key] ?: run {
            if (type == "IN" && t != null) { val nl = Lot(key, t.product, t.len, t.width, t.nw, 0); lots[key] = nl; nl }
            else return "none"
        }
        if (type == "IN") lot.qty += n
        else { if (lot.qty < n) return "short"; lot.qty -= n }
        addLog(type, lot, n)
        save(); return "ok"
    }
    fun undo() {
        if (logs.isEmpty()) return
        val l = logs[0]; val lot = lots[l.key]
        if (lot != null) lot.qty = maxOf(0, lot.qty - delta(l))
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
    private const val STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF312E81"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""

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

/* ================= HELPERS / PARSING ================= */
val IC = RegexOption.IGNORE_CASE
fun r2(d: Double): Double = Math.round(d * 100.0) / 100.0
fun numStr(d: Double): String = if (d == 0.0) "" else d.toString().removeSuffix(".0")
fun mm(w: String): String = w.substringBefore('/').trim()
fun canon(p: String): String {
    val s = p.trim()
    return if (s.contains("gloss", true)) "Thermal Gloss" else if (Regex("\\bmatt?e?\\b", IC).containsMatchIn(s)) "Thermal Matt" else s
}
fun prodShort(p: String): String = p.replace("Thermal", "", true).trim().ifEmpty { p }
fun lotKey(p: String, len: Double, w: String, nw: Double): String =
    p.uppercase().replace(" ", "") + "|" + numStr(len) + "|" + w.replace(" ", "").uppercase() + "|" + numStr(r2(nw))
fun numsOf(t: String): List<Double> =
    Regex("\\d+(?:[.,]\\d+)?").findAll(t).mapNotNull { it.value.replace(',', '.').toDoubleOrNull() }.toList()

fun csvRows(s: String): List<List<String>> {
    val rows = ArrayList<List<String>>()
    var row = ArrayList<String>()
    val sb = StringBuilder()
    var q = false
    var i = 0
    while (i < s.length) {
        val c = s[i]
        if (q) {
            if (c == '"') { if (i + 1 < s.length && s[i + 1] == '"') { sb.append('"'); i++ } else q = false } else sb.append(c)
        } else {
            when (c) {
                '"' -> q = true
                ',' -> { row.add(sb.toString()); sb.setLength(0) }
                '\n' -> { row.add(sb.toString()); sb.setLength(0); rows.add(row); row = ArrayList() }
                '\r' -> {}
                else -> sb.append(c)
            }
        }
        i++
    }
    if (sb.isNotEmpty() || row.isNotEmpty()) { row.add(sb.toString()); rows.add(row) }
    return rows
}

fun lotsFromCsv(text: String, fallbackProduct: String): List<SheetLot> {
    val rows = csvRows(text)
    if (rows.isEmpty()) return emptyList()
    val h = rows[0].map { it.trim().lowercase() }
    fun idx(def: Int, vararg k: String): Int {
        for ((i, x) in h.withIndex()) if (k.any { x.contains(it) }) return i
        return def
    }
    val iL = idx(0, "len"); val iW = idx(1, "width"); val iN = idx(2, "net", "wet", "wt"); val iQ = idx(3, "quant", "qty")
    val fb = canon(fallbackProduct)
    val out = LinkedHashMap<String, SheetLot>()
    for (r in rows.drop(1)) {
        fun cell(i: Int): String = if (i < r.size) r[i].trim() else ""
        val w = cell(iW).replace(Regex("\\s+"), "").replace(',', '.')
        val q = cell(iQ).replace(',', '.').toDoubleOrNull()?.toInt() ?: 0
        if (w.isEmpty() || q <= 0) continue
        val len = cell(iL).replace(',', '.').toDoubleOrNull() ?: 0.0
        val nw = r2(cell(iN).replace(',', '.').toDoubleOrNull() ?: 0.0)
        var p = cell(4)
        p = if (p.contains("gloss", true) || p.contains("mat", true)) canon(p) else fb
        val key = lotKey(p, len, w, nw)
        val ex = out[key]
        if (ex != null) ex.qty += q else out[key] = SheetLot(key, p, len, w, nw, q)
    }
    return out.values.toList()
}

fun mergeLots(l: List<SheetLot>): List<SheetLot> {
    val m = LinkedHashMap<String, SheetLot>()
    for (s in l) { val ex = m[s.key]; if (ex != null) ex.qty += s.qty else m[s.key] = SheetLot(s.key, s.product, s.len, s.width, s.nw, s.qty) }
    return m.values.toList()
}

fun sheetIdOf(s: String): String {
    val m = Regex("/d/([a-zA-Z0-9_-]+)").find(s)
    if (m != null) return m.groupValues[1]
    val t = s.trim()
    return if (t.matches(Regex("[a-zA-Z0-9_-]{20,}"))) t else ""
}

/* ---- sticker parsing ---- */
class L(val text: String, val box: Rect)
val FK = listOf("len", "width", "nw")
val LB = mapOf(
    "width" to Regex("WIDTH", IC),
    "len" to Regex("LENGTH(\\s*/?\\s*MTRS?\\.?)?|\\bLEN\\b", IC),
    "nw" to Regex("\\bNET\\s*(WT\\.?|WEIGHT)?(\\s*\\(?KGS?\\)?)?", IC))
val NUMV = Regex("\\d+([.,]\\d+)?")
val VL = mapOf(
    "width" to Regex("\\d+(\\s*/\\s*[\\d.,]+\\s*[\"”'″]*)?"),
    "len" to NUMV, "nw" to NUMV)
val FB = mapOf(
    "width" to Regex("WIDTH[^0-9\\n]{0,15}(\\d+(?:\\s*/\\s*[\\d.,]+\\s*[\"”'″]*)?)", IC),
    "len" to Regex("LEN(?:GTH)?[^0-9\\n]{0,20}(\\d+(?:[.,]\\d+)?)", IC),
    "nw" to Regex("\\bNET[^0-9\\n]{0,20}(\\d+(?:[.,]\\d+)?)", IC))
val WPAT = Regex("\\b(\\d{3})\\s*/\\s*(\\d{1,2}(?:[.,]\\d)?)\\b")
val LPAT = Regex("\\b(\\d{4})\\s*(?:M|MTR|MTRS|METER|METRE)S?\\b", IC)
val GLOSS = Regex("GLOSS", IC)
val MATT = Regex("\\bMATT?E?\\b", IC)

fun detectProduct(t: String): String = if (GLOSS.containsMatchIn(t)) "Thermal Gloss" else if (MATT.containsMatchIn(t)) "Thermal Matt" else ""
fun stickerScore(t: String): Int =
    FK.count { LB[it]!!.containsMatchIn(t) } + (if (WPAT.containsMatchIn(t)) 1 else 0) + (if (detectProduct(t).isNotEmpty()) 1 else 0)

fun parseRaw(ls: List<L>): Map<String, String> {
    val f = HashMap<String, String>()
    for (k in FK) {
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

fun norm(f: Map<String, String>): Map<String, String> {
    val o = HashMap<String, String>()
    o["product"] = canon(f["product"] ?: "")
    o["width"] = (f["width"] ?: "").replace(Regex("[\\s\"”'″]"), "").replace(',', '.')
    for (k in listOf("len", "nw")) {
        val n = (f[k] ?: "").replace(',', '.').toDoubleOrNull() ?: 0.0
        o[k] = if (n > 0) numStr(if (k == "nw") r2(n) else n) else ""
    }
    return o
}

fun extract(t: Text, defProd: String): Map<String, String> {
    val ls = ArrayList<L>()
    for (b in t.textBlocks) for (l in b.lines) { val bb = l.boundingBox ?: continue; ls.add(L(l.text, bb)) }
    val raw = HashMap(parseRaw(ls))
    for (k in FK) {
        if (raw[k].isNullOrEmpty()) {
            val v = FB[k]!!.find(t.text)?.groupValues?.getOrNull(1)
            if (!v.isNullOrEmpty()) raw[k] = v
        }
    }
    if (raw["width"].isNullOrEmpty()) { val m = WPAT.find(t.text); if (m != null) raw["width"] = m.value }
    if (raw["len"].isNullOrEmpty()) { val m = LPAT.find(t.text); if (m != null) raw["len"] = m.groupValues[1] }
    raw["product"] = detectProduct(t.text).ifEmpty { defProd }
    return norm(raw)
}

class ScanItem(var bmp: Bitmap?, var jpg: ByteArray?, var f: MutableMap<String, String>, val text: String) {
    var key: String? = null
    var picked: String? = null
    var state = 1
    var msg = ""
    var n = 1
    val nums: List<Double> = numsOf(text)
    val flat: String = text.replace(Regex("\\s"), "").replace(',', '.')
    val prodSeen: String = detectProduct(text)
}

class Fld(val k: String, val hint: String, val kind: Int = 0)

/* ================= ACTIVITY ================= */
class MainActivity : AppCompatActivity() {
    private val BLUE = 0xFF312E81.toInt(); private val BLUE2 = 0xFF4F46E5.toInt()
    private val GREEN = 0xFF16A34A.toInt(); private val ORANGE = 0xFFEA580C.toInt(); private val RED = 0xFFDC2626.toInt()
    private val AMBER = 0xFFD97706.toInt(); private val BG = 0xFFF4F6FA.toInt(); private val TXT = 0xFF0F172A.toInt()
    private val SUB = 0xFF64748B.toInt(); private val LINE = 0xFFE2E8F0.toInt()
    private val XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    private val PERIODS = listOf("Aaj", "7 din", "Is mahine", "Sab")

    private lateinit var homeV: ScrollView
    private lateinit var homeCol: LinearLayout
    private lateinit var stockV: LinearLayout
    private lateinit var stockList: LinearLayout
    private lateinit var chipRow: LinearLayout
    private lateinit var ledgerV: LinearLayout
    private lateinit var ledList: LinearLayout
    private lateinit var ledChips: LinearLayout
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

    private lateinit var camV: FrameLayout
    private lateinit var pv: PreviewView
    private lateinit var guide: View
    private lateinit var flashV: View
    private lateinit var camTitle: TextView
    private lateinit var camHint: TextView
    private lateinit var camInfo: TextView
    private lateinit var torchB: TextView
    private lateinit var autoB: TextView
    private lateinit var prodB: TextView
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
    private var armed = true
    private var emptyCount = 0
    @Volatile private var camActive = false
    private var lastFrameAt = 0L
    private var stableCount = 0
    private val camBatch = ArrayList<ScanItem>()
    private val camExec = Executors.newSingleThreadExecutor()
    private val analysisExec = Executors.newSingleThreadExecutor()

    private var tab = 0
    private var scanMode = "IN"
    private var stockFilter = "S"
    private var histFilter = ""
    private var ledPeriod = 2
    private var ledProd = ""
    private var query = ""
    private var histLimit = 60
    private var pending = ByteArray(0)
    private val collapsed = HashSet<String>()
    private val reviewItems = ArrayList<ScanItem>()
    private val recog = TextRecognition.getClient(TextRecognizerOptions.DEFAULT_OPTIONS)
    private var tg: ToneGenerator? = null
    private val df = SimpleDateFormat("dd MMM, HH:mm", Locale.getDefault())

    private val camPerm = registerForActivityResult(ActivityResultContracts.RequestPermission()) { ok ->
        if (ok) openCamera() else toast("Camera permission chahiye (Settings > Apps > NC Box Stock)")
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
    private val csvOpener = registerForActivityResult(ActivityResultContracts.OpenDocument()) { u ->
        if (u != null) {
            try {
                val s = contentResolver.openInputStream(u)!!.bufferedReader().readText()
                val l = lotsFromCsv(s, Store.defProd)
                if (l.isEmpty()) toast("File mein koi valid row nahi mili") else askImport(l)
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
    private fun errorDialog(msg: String) { AlertDialog.Builder(this).setMessage(msg).setPositiveButton("OK", null).show() }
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
        background = rounded(if (sel) BLUE else Color.WHITE, 20); setPadding(dp(14), dp(8), dp(14), dp(8))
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
    private fun periodFrom(p: Int): Long {
        val td = startOfDay()
        val c = Calendar.getInstance(); c.set(Calendar.DAY_OF_MONTH, 1)
        return when (p) { 0 -> td; 1 -> td - 6 * 86400000L; 2 -> startOfDay(c.timeInMillis); else -> 0L }
    }
    @Suppress("DEPRECATION")
    private fun feedback(ok: Boolean) {
        try { tg?.startTone(if (ok) ToneGenerator.TONE_PROP_BEEP else ToneGenerator.TONE_PROP_NACK, if (ok) 150 else 300) } catch (e: Exception) {}
        try { val vb = getSystemService(Context.VIBRATOR_SERVICE) as Vibrator; vb.vibrate(if (ok) 50L else 200L) } catch (e: Exception) {}
    }
    private fun showLoading(m: String) { loadingTv.text = m; loadingV.visibility = View.VISIBLE }
    private fun hideLoading() { loadingV.visibility = View.GONE }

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
            hint = "🔍  Width / product / kg search"; isSingleLine = true; textSize = 15f
            setPadding(dp(16), dp(12), dp(16), dp(12)); background = rounded(Color.WHITE, 14); elevation = dp(1).toFloat()
            addTextChangedListener(object : TextWatcher {
                override fun afterTextChanged(s: Editable?) { query = s.toString().trim().uppercase(); renderStock() }
                override fun beforeTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
                override fun onTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
            })
        }
        chipRow = hbox().apply { setPadding(0, dp(10), 0, dp(10)) }
        stockList = vbox().apply { setPadding(0, 0, 0, dp(100)) }
        stockV.addView(search, lp()); stockV.addView(chipRow, lp())
        stockV.addView(ScrollView(this).apply { addView(stockList); isVerticalScrollBarEnabled = false }, lp(-1, 0).apply { weight = 1f })

        ledgerV = vbox().apply { setPadding(dp(14), dp(14), dp(14), 0) }
        ledChips = vbox().apply { setPadding(0, 0, 0, dp(10)) }
        ledList = vbox().apply { setPadding(0, 0, 0, dp(100)) }
        ledgerV.addView(ledChips, lp())
        ledgerV.addView(ScrollView(this).apply { addView(ledList); isVerticalScrollBarEnabled = false }, lp(-1, 0).apply { weight = 1f })

        histV = vbox().apply { setPadding(dp(14), dp(14), dp(14), 0) }
        histChips = hbox().apply { setPadding(0, 0, 0, dp(10)) }
        histList = vbox().apply { setPadding(0, 0, 0, dp(100)) }
        histV.addView(histChips, lp())
        histV.addView(ScrollView(this).apply { addView(histList); isVerticalScrollBarEnabled = false }, lp(-1, 0).apply { weight = 1f })

        moreCol = vbox().apply { setPadding(dp(14), dp(14), dp(14), dp(30)) }
        moreV = ScrollView(this).apply { addView(moreCol); isVerticalScrollBarEnabled = false }

        for (v in listOf<View>(homeV, stockV, ledgerV, histV, moreV)) content.addView(v, FrameLayout.LayoutParams(-1, -1))

        fab = tv("📷", 26f).apply {
            gravity = Gravity.CENTER; background = oval(BLUE); elevation = dp(8).toFloat()
            setOnClickListener { scanChooser() }; press(this)
        }
        content.addView(fab, FrameLayout.LayoutParams(dp(64), dp(64), Gravity.BOTTOM or Gravity.END).apply { setMargins(0, 0, dp(18), dp(18)) })

        val nav = hbox().apply { setBackgroundColor(Color.WHITE); elevation = dp(10).toFloat(); setPadding(dp(4), dp(6), dp(4), dp(6)) }
        navs = listOf("🏠\nHome", "📦\nStock", "📒\nLedger", "🕘\nHistory", "⚙\nMore").mapIndexed { i, t ->
            TextView(this).apply { text = t; gravity = Gravity.CENTER; textSize = 11f; setPadding(0, dp(8), 0, dp(8)); setOnClickListener { showTab(i) } }
        }
        navs.forEach { nav.addView(it, lp(0, -2).apply { weight = 1f; setMargins(dp(2), 0, dp(2), 0) }) }
        col.addView(nav, lp())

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

        loadingV = FrameLayout(this).apply { setBackgroundColor(0xCC312E81.toInt()); visibility = View.GONE; isClickable = true }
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
        val all = listOf<View>(homeV, stockV, ledgerV, histV, moreV)
        all.forEachIndexed { n, v -> v.visibility = if (n == i) View.VISIBLE else View.GONE }
        navs.forEachIndexed { n, t ->
            t.setTextColor(if (n == i) BLUE else SUB)
            t.setTypeface(null, if (n == i) Typeface.BOLD else Typeface.NORMAL)
            t.background = if (n == i) rounded(0xFFE0E7FF.toInt(), 12) else null
        }
        val v = all[i]; v.alpha = 0f; v.animate().alpha(1f).setDuration(180).start()
        fab.visibility = if (i == 4) View.GONE else View.VISIBLE
        refresh()
    }
    private fun refresh() {
        when (tab) { 0 -> renderHome(); 1 -> renderStock(); 2 -> renderLedger(); 3 -> renderHist(); 4 -> renderMore() }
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
        camTitle = tv("", 16f, true, Color.WHITE)
        top.addView(camTitle, lp(0, -2).apply { weight = 1f })
        prodB = tv("", 12f, true, Color.WHITE).apply { setPadding(dp(12), dp(6), dp(12), dp(6)); setOnClickListener {
            Store.defProd = if (Store.defProd.contains("Mat", true)) "Thermal Gloss" else "Thermal Matt"; styleProd() } }
        torchB = tv("🔦", 20f).apply { alpha = 0.6f; setPadding(dp(10), dp(4), dp(10), dp(4)); setOnClickListener { toggleTorch() } }
        autoB = tv("AUTO", 12f, true, Color.WHITE).apply { setPadding(dp(12), dp(6), dp(12), dp(6)); setOnClickListener { autoOn = !autoOn; styleAuto() } }
        top.addView(prodB, lp(-2, -2).apply { rightMargin = dp(6) }); top.addView(torchB); top.addView(autoB)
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
    private fun styleProd() {
        val m = Store.defProd.contains("Mat", true)
        prodB.text = if (m) "MATT" else "GLOSS"
        prodB.background = rounded(if (m) 0xFF7C3AED.toInt() else 0xFF0EA5E9.toInt(), 14)
    }
    private fun camSay(m: String, good: Boolean) { camHint.text = m; guide.background = guideBg(if (good) GREEN else Color.WHITE) }
    private fun flash() { flashV.alpha = 0.75f; flashV.animate().alpha(0f).setDuration(200).start() }
    private fun toggleTorch() {
        val c = camera ?: return
        torchOn = !torchOn; c.cameraControl.enableTorch(torchOn); torchB.alpha = if (torchOn) 1f else 0.6f
    }
    private fun updateDone() {
        val tot = camBatch.sumOf { it.n }
        doneB.text = "DONE ($tot) ✓"; doneB.visibility = View.VISIBLE
    }

    private fun scanChooser() {
        AlertDialog.Builder(this).setTitle("Kya karna hai?")
            .setItems(arrayOf("⬇  Scan IN (box add)", "⬆  Scan OUT (box nikalna)", "✏  Manual IN", "✏  Manual OUT")) { _, w ->
                when (w) { 0 -> startScan("IN"); 1 -> startScan("OUT"); 2 -> manualIn(); else -> manualOut() }
            }.show()
    }
    private fun startScan(m: String) {
        scanMode = m
        if (ContextCompat.checkSelfPermission(this, Manifest.permission.CAMERA) == PackageManager.PERMISSION_GRANTED) openCamera()
        else camPerm.launch(Manifest.permission.CAMERA)
    }

    private fun openCamera() {
        camBatch.clear(); capturing = false; camBusy = false; stableCount = 0; emptyCount = 0; armed = true
        torchOn = false; torchB.alpha = 0.6f
        camTitle.text = if (scanMode == "IN") "Scan IN ⬇" else "Scan OUT ⬆"
        styleAuto(); styleProd(); camSay("Box ka sticker frame ke andar rakho", false)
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
        else confirm("${camBatch.sumOf { it.n }} box ka scan discard kar dun?") { camBatch.clear(); closeCamera() }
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
            try { if (rt.isSuccessful) onDetect(stickerScore(rt.result.text)) } catch (e: Exception) {}
            camBusy = false; px.close()
        }
    }
    private fun onDetect(score: Int) {
        if (!camActive || capturing) return
        if (score >= 2) {
            emptyCount = 0; stableCount++
            if (armed) {
                camSay("Sticker mila ✔ haath sthir rakho", true)
                if (stableCount >= 2) { stableCount = 0; armed = false; capture(true) }
            } else camSay("Scan ho gaya ✔ ab agla box dikhao", true)
        } else {
            stableCount = 0; emptyCount++
            if (emptyCount >= 2) armed = true
            camSay("Box ka sticker frame ke andar rakho", false)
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
        val nothing = si.f["width"].isNullOrEmpty() && (si.f["nw"]?.toDoubleOrNull() ?: 0.0) <= 0.0 && si.nums.size < 2
        if (nothing && auto) { armed = true; camSay("Sticker clear nahi padha, thoda paas ya sthir rakho", false); return }
        val mk = si.key
        val ex = if (mk != null) camBatch.firstOrNull { it.key == mk } else null
        if (ex != null) {
            ex.n += 1; ex.bmp = si.bmp; ex.jpg = si.jpg
            feedback(true); thumbB.setImageBitmap(si.bmp)
            camInfo.setTextColor(0xFF86EFAC.toInt())
            val lt = Store.lots[mk]
            camInfo.text = if (lt != null && scanMode == "OUT") "${prodShort(lt.product)} ${lt.width}  ×${ex.n} box"
            else "${prodShort(si.f["product"] ?: "")} ${si.f["width"] ?: ""}  ×${ex.n} box"
            camSay("✔ Count: ${ex.n} box. Agla box dikhao ya DONE", true)
            updateDone(); return
        }
        camBatch.add(si); feedback(true)
        thumbB.setImageBitmap(si.bmp)
        camInfo.setTextColor(if (si.state == 0) 0xFF86EFAC.toInt() else 0xFFFCD34D.toInt())
        val lt2 = si.key?.let { Store.lots[it] }
        camInfo.text = if (scanMode == "OUT" && lt2 != null) "${prodShort(lt2.product)} ${lt2.width} · ${numStr(lt2.nw)}kg  —  ${si.msg}"
        else "${prodShort(si.f["product"] ?: "")} ${si.f["width"] ?: "?"}  —  ${si.msg}"
        camSay("✔ Scan hua! Agla box dikhao ya DONE dabao", true)
        updateDone()
    }

    private fun ocrBitmap(bmp: Bitmap, cb: (ScanItem) -> Unit) {
        val img = InputImage.fromBitmap(bmp, 0)
        recog.process(img).addOnCompleteListener { t ->
            var text = ""
            var f: Map<String, String> = norm(mapOf("product" to Store.defProd))
            if (t.isSuccessful) { val r = t.result; text = r.text; f = extract(r, Store.defProd) }
            val th = Bitmap.createScaledBitmap(bmp, 240, (240f * bmp.height / bmp.width).toInt().coerceAtLeast(1), true)
            val bo = ByteArrayOutputStream()
            bmp.compress(Bitmap.CompressFormat.JPEG, 70, bo)
            cb(ScanItem(th, bo.toByteArray(), f.toMutableMap(), text))
        }
    }

    /* ---------- MATCHING / REVIEW LOGIC ---------- */
    private fun scoreLot(l: Lot, si: ScanItem): Int {
        var s = 0
        val wmm = mm(l.width).toDoubleOrNull()
        if (wmm != null && si.nums.any { it == wmm }) s += 4
        if (l.width.isNotEmpty() && si.flat.contains(l.width)) s += 2
        if (l.nw > 0 && si.nums.any { Math.abs(it - l.nw) < 0.011 }) s += 5
        if (l.len > 0 && si.nums.any { it == l.len }) s += 2
        if (si.prodSeen.isNotEmpty()) { if (si.prodSeen.equals(l.product, true)) s += 2 else s -= 3 }
        else if (l.product.equals(Store.defProd, true)) s += 1
        return s
    }

    private fun evalItem(si: ScanItem) {
        val f = si.f
        if (scanMode == "IN") {
            val p = f["product"] ?: ""; val w = f["width"] ?: ""; val nw = f["nw"]?.toDoubleOrNull() ?: 0.0
            var len = f["len"]?.toDoubleOrNull() ?: 0.0
            if (len == 0.0 && w.isNotEmpty() && nw > 0) {
                val ex = Store.lots.values.firstOrNull { it.product.equals(p, true) && mm(it.width) == mm(w) && Math.abs(it.nw - nw) < 0.03 }
                if (ex != null) { len = ex.len; f["len"] = numStr(len) }
            }
            if (p.isEmpty() || w.isEmpty() || nw <= 0 || nw >= 5000) {
                si.key = null; si.state = 1
                si.msg = "Dekho: " + listOf(if (p.isEmpty()) "Product" else "", if (w.isEmpty()) "Width" else "",
                    if (nw <= 0 || nw >= 5000) "Net wt" else "").filter { it.isNotEmpty() }.joinToString(", ") + " (tap karo)"
                return
            }
            val k = lotKey(p, len, w, nw); si.key = k
            val ex = Store.lots[k]
            si.state = 0
            si.msg = if (ex != null) "Jud jayega · abhi ${ex.qty} box" else "Naya lot banega"
        } else {
            val pk = si.picked
            if (pk != null && Store.lots.containsKey(pk)) {
                si.key = pk; si.state = 0; si.msg = "Stock: ${Store.lots[pk]!!.qty} box"; return
            }
            val all = Store.lots.values.filter { it.qty > 0 }
            if (all.isEmpty()) { si.key = null; si.state = 1; si.msg = "Stock khali hai, pehle import karo"; return }
            val ranked = all.map { Pair(it, scoreLot(it, si)) }.sortedByDescending { it.second }
            val best = ranked[0]
            val second = if (ranked.size > 1) ranked[1].second else -100
            if (best.second >= 6 && best.second - second >= 3) {
                si.key = best.first.key; si.state = 0; si.msg = "Match ✔ · stock ${best.first.qty} box"
            } else if (best.second >= 4) {
                si.key = null; si.state = 1; si.msg = "Kai lots milte-julte hain, tap karke chuno"
            } else {
                si.key = null; si.state = 1; si.msg = "Sticker se lot nahi mila (tap karke chuno)"
            }
        }
    }

    private fun evalAll() {
        val used = HashMap<String, Int>()
        for (si in reviewItems) {
            evalItem(si)
            if (si.state == 0 && scanMode == "OUT") {
                val k = si.key ?: continue
                val lot = Store.lots[k] ?: continue
                val u = (used[k] ?: 0) + si.n
                used[k] = u
                if (u > lot.qty) { si.state = 2; si.msg = "Stock mein sirf ${lot.qty} box hain" }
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
            fab.visibility = if (tab == 4) View.GONE else View.VISIBLE
        }.start()
    }

    private fun renderReview() {
        reviewList.removeAllViews()
        val readyBoxes = reviewItems.filter { it.state == 0 }.sumOf { it.n }
        reviewTitle.text = "Scan Review – $scanMode"
        reviewSub.text = "${reviewItems.size} lot  ·  ${reviewItems.sumOf { it.n }} box  ·  $readyBoxes ready"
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
            c.addView(img, lp(dp(68), dp(68)).apply { rightMargin = dp(12) })
            val lot = if (scanMode == "OUT") si.key?.let { Store.lots[it] } else null
            val prod = lot?.product ?: (si.f["product"] ?: "")
            val w = lot?.width ?: (si.f["width"] ?: "")
            val len = lot?.let { numStr(it.len) } ?: (si.f["len"] ?: "")
            val nw = lot?.let { numStr(it.nw) } ?: (si.f["nw"] ?: "")
            val mid = vbox()
            mid.addView(tv("${if (prod.isEmpty()) "Product ?" else prodShort(prod)} | ${if (w.isEmpty()) "Width ?" else w}", 16f, true))
            mid.addView(tv("${if (len.isEmpty()) "—" else len} m  ·  ${if (nw.isEmpty()) "—" else nw} kg / box", 12f, false, SUB))
            val col = if (si.state == 0) GREEN else if (si.state == 1) AMBER else RED
            mid.addView(tv(si.msg, 12f, true, col).apply {
                background = rounded((col and 0xFFFFFF) or 0x22000000, 8); setPadding(dp(8), dp(3), dp(8), dp(3))
            }, lp(-2, -2).apply { topMargin = dp(6) })
            c.addView(mid, lp(0, -2).apply { weight = 1f })
            val step = vbox().apply { gravity = Gravity.CENTER }
            step.addView(tv("＋", 20f, true, BLUE2).apply {
                gravity = Gravity.CENTER; setPadding(dp(12), dp(4), dp(12), dp(4))
                setOnClickListener { si.n += 1; evalAll(); renderReview() }
            })
            step.addView(tv(si.n.toString(), 18f, true).apply { gravity = Gravity.CENTER })
            step.addView(tv("－", 20f, true, RED).apply {
                gravity = Gravity.CENTER; setPadding(dp(12), dp(4), dp(12), dp(4))
                setOnClickListener {
                    if (si.n > 1) { si.n -= 1; evalAll(); renderReview() }
                    else { reviewItems.remove(si); if (reviewItems.isEmpty()) closeReview() else { evalAll(); renderReview() } }
                }
            })
            c.addView(step)
            reviewList.addView(c); appear(c, idx)
        }
        confirmBtn.text = "CONFIRM $scanMode  ($readyBoxes box)"
        confirmBtn.background = rounded(if (readyBoxes == 0) 0xFF94A3B8.toInt() else if (scanMode == "IN") GREEN else ORANGE, 14)
    }

    private fun editItem(si: ScanItem) {
        if (scanMode == "OUT") { pickLot(si); return }
        form("Box ki detail check karo",
            listOf(Fld("product", "PRODUCT (Thermal Gloss / Thermal Matt)", 2), Fld("width", "WIDTH (495/19.5)"),
                Fld("len", "LENGTH (MTR)", 1), Fld("nw", "NET WT (KG per box)", 1)), si.f) { m ->
            si.f = norm(m).toMutableMap(); si.picked = null; evalAll(); renderReview(); true
        }
    }
    private fun pickLot(si: ScanItem) {
        chooseLot(si) { lot -> si.picked = lot.key; evalAll(); renderReview() }
    }
    private fun chooseLot(si: ScanItem?, cb: (Lot) -> Unit) {
        val all = Store.lots.values.filter { it.qty > 0 }
        if (all.isEmpty()) { toast("Stock khali hai"); return }
        val ranked: List<Lot> = if (si != null) all.map { Pair(it, scoreLot(it, si)) }.sortedByDescending { it.second }.map { it.first }
        else all.sortedWith(compareBy<Lot>({ it.product }, { -(mm(it.width).toIntOrNull() ?: 0) }, { it.nw }))
        val ly = vbox().apply { setPadding(dp(16), dp(8), dp(16), 0) }
        val search = EditText(this)
        search.hint = "🔍 Width ya kg likho (jaise 495 ya 27.74)"; search.isSingleLine = true
        val lv = ListView(this)
        ly.addView(search, lp()); ly.addView(lv, lp(-1, dp(360)))
        var shown: List<Lot> = emptyList()
        val ad = ArrayAdapter<String>(this, android.R.layout.simple_list_item_1, ArrayList<String>())
        lv.adapter = ad
        fun refill() {
            val q = search.text.toString().trim().uppercase()
            shown = if (q.isEmpty()) ranked.take(60)
            else ranked.filter { (it.product + " " + it.width + " " + numStr(it.nw) + " " + numStr(it.len)).uppercase().contains(q) }.take(60)
            ad.clear()
            ad.addAll(shown.map { "${prodShort(it.product)} | ${it.width} | ${numStr(it.len)}m | ${numStr(it.nw)}kg  →  ${it.qty} box" })
            ad.notifyDataSetChanged()
        }
        search.addTextChangedListener(object : TextWatcher {
            override fun afterTextChanged(s: Editable?) { refill() }
            override fun beforeTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
            override fun onTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
        })
        val d = AlertDialog.Builder(this).setTitle("Kaunsa lot?").setView(ly).setNegativeButton("Cancel", null).create()
        lv.setOnItemClickListener { _, _, i, _ -> if (i < shown.size) { val l = shown[i]; d.dismiss(); cb(l) } }
        refill(); d.show()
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
            val k = si.key ?: continue
            val t = Lot(k, si.f["product"] ?: "", si.f["len"]?.toDoubleOrNull() ?: 0.0, si.f["width"] ?: "", si.f["nw"]?.toDoubleOrNull() ?: 0.0, 0)
            val res = Store.commit(scanMode, k, si.n, t)
            if (res == "ok") { ok += si.n; done.add(si) }
        }
        reviewItems.removeAll(done)
        if (ok > 0) { feedback(true); toast("$ok box $scanMode ho gaye ✔") } else { feedback(false); toast("Kuch save nahi hua, items check karo") }
        evalAll(); refresh()
        if (reviewItems.isEmpty()) closeReview() else renderReview()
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
    private fun action(icon: String, title: String, sub: String, click: () -> Unit): View {
        val r = hbox().apply { setPadding(0, dp(12), 0, dp(12)); setOnClickListener { click() } }
        r.addView(tv(icon, 22f), lp(dp(40), -2))
        val m = vbox(); m.addView(tv(title, 15f, true)); m.addView(tv(sub, 12f, false, SUB))
        r.addView(m, lp(0, -2).apply { weight = 1f }); r.addView(tv("›", 22f, false, SUB))
        press(r); return r
    }
    private fun logRow(l: Entry): View {
        val r = hbox().apply { setPadding(0, dp(9), 0, dp(9)); setOnClickListener { lotDialog(l.key) } }
        val col = when (l.type) { "IN" -> GREEN; "OUT" -> ORANGE; else -> BLUE2 }
        val icon = when (l.type) { "IN" -> "↓"; "OUT" -> "↑"; else -> "≈" }
        r.addView(tv(icon, 18f, true, Color.WHITE).apply { gravity = Gravity.CENTER; background = oval(col) }, lp(dp(38), dp(38)).apply { rightMargin = dp(12) })
        val mid = vbox(); mid.addView(tv("${prodShort(l.product)} | ${l.width}", 15f, true)); mid.addView(tv("${numStr(l.len)} m · ${numStr(l.nw)} kg", 12f, false, SUB))
        r.addView(mid, lp(0, -2).apply { weight = 1f })
        val d = delta(l)
        val amt = (if (d >= 0) "+" else "−") + "${Math.abs(d)} box" + (if (l.type == "ADJ") " (adj)" else "")
        val right = vbox().apply { gravity = Gravity.END }
        right.addView(tv(amt, 14f, true, col)); right.addView(tv(fd(l.t), 11f, false, SUB))
        r.addView(right); return r
    }
    private fun renderHome() {
        homeCol.removeAllViews()
        val ls = Store.lots.values.filter { it.qty > 0 }
        val boxes = ls.sumOf { it.qty }
        val t0 = startOfDay()
        val inT = Store.logs.filter { it.type == "IN" && it.t >= t0 }.sumOf { it.n }
        val outT = Store.logs.filter { it.type == "OUT" && it.t >= t0 }.sumOf { it.n }
        val gl = ls.filter { it.product.contains("Gloss", true) }.sumOf { it.qty }
        val mt = ls.filter { it.product.contains("Mat", true) }.sumOf { it.qty }
        val hero = vbox().apply {
            background = GradientDrawable(GradientDrawable.Orientation.TL_BR, intArrayOf(BLUE, BLUE2)).apply {
                val r = dp(28).toFloat(); cornerRadii = floatArrayOf(0f, 0f, 0f, 0f, r, r, r, r)
            }
            setPadding(dp(20), dp(22), dp(20), dp(26))
        }
        hero.addView(tv("NOVACOAT", 12f, true, 0xB3FFFFFF.toInt()))
        hero.addView(tv("Box Stock Manager", 22f, true, Color.WHITE))
        val big = tv("0 box", 36f, true, Color.WHITE).apply { setPadding(0, dp(18), 0, 0) }
        hero.addView(big)
        hero.addView(tv("${ls.size} lots  ·  Gloss $gl  ·  Matt $mt", 13f, false, 0xCCFFFFFF.toInt()))
        homeCol.addView(hero, lp())
        countUp(big, boxes.toDouble()) { "${it.toInt()} box" }

        val body = vbox().apply { setPadding(dp(14), dp(16), dp(14), dp(100)) }
        homeCol.addView(body, lp())
        val act = hbox()
        act.addView(actionBtn("⬇", "SCAN IN", GREEN) { startScan("IN") }, lp(0, -2).apply { weight = 1f; rightMargin = dp(6) })
        act.addView(actionBtn("⬆", "SCAN OUT", ORANGE) { startScan("OUT") }, lp(0, -2).apply { weight = 1f; leftMargin = dp(6) })
        body.addView(act, lp().apply { bottomMargin = dp(14) })

        val xc = card(8)
        addRow(xc, action("📥", "Google Sheet se import", "Sheet ka stock app mein le aao") { importFromSheet() })
        addRow(xc, action("📒", "Ledger", "Opening, IN, OUT aur Closing box") { showTab(2) })
        addRow(xc, action("📊", "Excel Report", "Box stock, ledger aur IN/OUT ki Excel file") { reportDialog() })
        body.addView(xc, lp())

        val kr = hbox().apply { weightSum = 3f }
        kr.addView(kpi("Aaj IN (box)", inT.toString(), GREEN)); kr.addView(kpi("Aaj OUT (box)", outT.toString(), ORANGE))
        kr.addView(kpi("Lots", ls.size.toString(), BLUE))
        body.addView(kr, lp())

        if (ls.isNotEmpty()) {
            val gc = card(); gc.addView(tv("Stock by Width (box)", 15f, true).apply { setPadding(0, 0, 0, dp(8)) })
            val g = ls.groupBy { it.width }.map { Pair(it.key, it.value.sumOf { r -> r.qty }) }.sortedByDescending { it.second }.take(6)
            val mx = g[0].second.toFloat()
            for ((k, v) in g) {
                val row = hbox().apply { setPadding(0, dp(5), 0, dp(5)) }
                row.addView(tv(k, 12f, true, SUB), lp(dp(84), -2))
                val bar = LinearLayout(this).apply { weightSum = 1f }
                val fr = maxOf(v / mx, 0.04f)
                bar.addView(View(this).apply { background = rounded(BLUE2, 5) }, LinearLayout.LayoutParams(0, dp(10), fr))
                row.addView(bar, lp(0, -2).apply { weight = 1f })
                row.addView(tv(" $v", 12f, true).apply { setPadding(dp(8), 0, 0, 0) })
                gc.addView(row)
            }
            body.addView(gc, lp())
        }

        val rc = card()
        val hd = hbox()
        hd.addView(tv("Recent Activity", 15f, true), lp(0, -2).apply { weight = 1f })
        hd.addView(tv("Sab ›", 13f, true, BLUE).apply { setOnClickListener { showTab(3) } })
        rc.addView(hd, lp())
        if (Store.logs.isEmpty()) rc.addView(emptyState("📦", "Abhi koi entry nahi.\nPehle Google Sheet se stock import karo"))
        else Store.logs.take(6).forEach { addRow(rc, logRow(it)) }
        body.addView(rc, lp())
        for (i in 0 until body.childCount) appear(body.getChildAt(i), i)
    }

    /* ---------- STOCK ---------- */
    private fun lotRow(l: Lot): View {
        val row = hbox().apply { setPadding(0, dp(10), 0, dp(10)); setOnClickListener { lotDialog(l.key) } }
        val mid = vbox()
        mid.addView(tv("${numStr(l.nw)} kg / box", 15f, true))
        mid.addView(tv("${numStr(l.len)} m", 12f, false, SUB))
        row.addView(mid, lp(0, -2).apply { weight = 1f })
        val col = if (l.qty > 0) GREEN else RED
        row.addView(tv("${l.qty} box", 14f, true, col).apply {
            background = rounded((col and 0xFFFFFF) or 0x22000000, 10); setPadding(dp(12), dp(5), dp(12), dp(5))
        })
        return row
    }
    private fun renderStock() {
        chipRow.removeAllViews()
        listOf("S" to "Stock", "G" to "Gloss", "M" to "Matt", "Z" to "Khatam").forEach { (k, l) ->
            chipRow.addView(chip(l, stockFilter == k) { stockFilter = k; renderStock() })
        }
        stockList.removeAllViews()
        val a = Store.lots.values.filter {
            val okF = when (stockFilter) {
                "G" -> it.qty > 0 && it.product.contains("Gloss", true)
                "M" -> it.qty > 0 && it.product.contains("Mat", true)
                "Z" -> it.qty == 0
                else -> it.qty > 0
            }
            okF && (query.isEmpty() || (it.product + " " + it.width + " " + numStr(it.nw) + " " + numStr(it.len)).uppercase().contains(query))
        }
        val sc = card()
        sc.addView(tv("${a.sumOf { it.qty }} box", 20f, true))
        sc.addView(tv("${a.size} lots", 13f, false, SUB))
        stockList.addView(sc); appear(sc, 0)
        if (a.isEmpty()) { stockList.addView(emptyState("📦", "Koi lot nahi mila.\nMore → Google Sheet se import karo")); return }
        val groups = a.groupBy { it.product + "|" + it.width }.values
            .sortedWith(compareBy<List<Lot>>({ it[0].product }, { -(mm(it[0].width).toIntOrNull() ?: 0) }))
        var idx = 1
        for (v in groups) {
            val gk = v[0].product + "|" + v[0].width
            val c = card(0)
            val head = hbox().apply { setPadding(dp(14), dp(14), dp(14), dp(14)) }
            val left = vbox()
            left.addView(tv("${prodShort(v[0].product)} | ${v[0].width}", 15f, true, BLUE))
            left.addView(tv("${v.size} lot", 12f, false, SUB))
            head.addView(left, lp(0, -2).apply { weight = 1f })
            head.addView(tv("${v.sumOf { it.qty }} box", 15f, true))
            val arrow = tv(if (gk in collapsed) "  ▾" else "  ▴", 14f, true, SUB); head.addView(arrow)
            val bodyV = vbox().apply { setPadding(dp(14), 0, dp(14), dp(6)) }
            v.sortedByDescending { it.len }.forEach { addRow(bodyV, lotRow(it)) }
            if (gk in collapsed) bodyV.visibility = View.GONE
            head.setOnClickListener {
                if (gk in collapsed) { collapsed.remove(gk); bodyV.visibility = View.VISIBLE; arrow.text = "  ▴" }
                else { collapsed.add(gk); bodyV.visibility = View.GONE; arrow.text = "  ▾" }
            }
            press(head)
            c.addView(head, lp()); c.addView(bodyV, lp())
            stockList.addView(c); appear(c, idx++)
        }
    }

    /* ---------- LEDGER ---------- */
    private fun ledgerRows(from: Long): List<LRow> {
        val byKey = HashMap<String, MutableList<Entry>>()
        for (e in Store.logs) if (e.t >= from) byKey.getOrPut(e.key) { ArrayList() }.add(e)
        val res = ArrayList<LRow>()
        for (lot in Store.lots.values) {
            var inn = 0; var out = 0
            for (e in byKey[lot.key] ?: emptyList<Entry>()) { val d = delta(e); if (d >= 0) inn += d else out += -d }
            val open = lot.qty - inn + out
            if (lot.qty > 0 || inn > 0 || out > 0 || open > 0) res.add(LRow(lot, open, inn, out, lot.qty))
        }
        return res
    }
    private fun z(v: Int) = if (v == 0) "-" else v.toString()
    private fun ledRow(name: View, a: String, b: String, c: String, d: String, bold: Boolean, hdr: Boolean = false): LinearLayout {
        val r = hbox()
        r.addView(name, lp(0, -2).apply { weight = 1f })
        val cols = listOf(a, b, c, d)
        val colr = listOf(TXT, GREEN, ORANGE, BLUE)
        for (i in 0 until 4) r.addView(tv(cols[i], if (hdr) 11f else 13f, bold, if (hdr) SUB else colr[i]).apply { gravity = Gravity.END }, lp(dp(46), -2))
        return r
    }
    private fun renderLedger() {
        ledChips.removeAllViews()
        val r1 = hbox()
        PERIODS.forEachIndexed { i, l -> r1.addView(chip(l, ledPeriod == i) { ledPeriod = i; renderLedger() }) }
        val r2 = hbox().apply { setPadding(0, dp(8), 0, 0) }
        listOf("" to "Sab", "G" to "Gloss", "M" to "Matt").forEach { (k, l) -> r2.addView(chip(l, ledProd == k) { ledProd = k; renderLedger() }) }
        ledChips.addView(r1); ledChips.addView(r2)

        ledList.removeAllViews()
        val rows = ledgerRows(periodFrom(ledPeriod)).filter {
            when (ledProd) { "G" -> it.lot.product.contains("Gloss", true); "M" -> it.lot.product.contains("Mat", true); else -> true }
        }
        val so = rows.sumOf { it.open }; val si = rows.sumOf { it.inn }; val sx = rows.sumOf { it.out }; val sc = rows.sumOf { it.close }
        val tc = card()
        tc.addView(tv("Opening $so  +  IN $si  −  OUT $sx  =  Closing $sc", 14f, true))
        tc.addView(tv("box  ·  Import / Adjust bhi IN ya OUT mein gine gaye hain", 11f, false, SUB).apply { setPadding(0, dp(4), 0, 0) })
        ledList.addView(tc); appear(tc, 0)
        if (rows.isEmpty()) { ledList.addView(emptyState("📒", "Is period mein koi stock ya movement nahi")); return }

        val hc = card(10)
        hc.addView(ledRow(tv("Product | Width", 11f, true, SUB), "Open", "IN", "OUT", "Close", true, true))
        ledList.addView(hc)
        val groups = rows.groupBy { it.lot.product + "|" + it.lot.width }.values
            .sortedWith(compareBy<List<LRow>>({ it[0].lot.product }, { -(mm(it[0].lot.width).toIntOrNull() ?: 0) }))
        var idx = 1
        for (g in groups) {
            val gk = "L" + g[0].lot.product + "|" + g[0].lot.width
            val c = card(0)
            val head = ledRow(tv("${prodShort(g[0].lot.product)} | ${g[0].lot.width}", 14f, true, BLUE),
                z(g.sumOf { it.open }), z(g.sumOf { it.inn }), z(g.sumOf { it.out }), z(g.sumOf { it.close }), true)
            head.setPadding(dp(14), dp(14), dp(10), dp(14))
            val bodyV = vbox().apply { setPadding(dp(14), 0, dp(10), dp(6)) }
            g.sortedByDescending { it.lot.len }.forEach { r ->
                val row = ledRow(tv("${numStr(r.lot.len)}m · ${numStr(r.lot.nw)}kg", 12f, false, SUB),
                    z(r.open), z(r.inn), z(r.out), z(r.close), false)
                row.setPadding(0, dp(9), 0, dp(9))
                row.setOnClickListener { lotLedger(r.lot.key) }
                addRow(bodyV, row)
            }
            if (gk in collapsed) bodyV.visibility = View.GONE
            head.setOnClickListener {
                if (gk in collapsed) { collapsed.remove(gk); bodyV.visibility = View.VISIBLE } else { collapsed.add(gk); bodyV.visibility = View.GONE }
            }
            press(head)
            c.addView(head, lp()); c.addView(bodyV, lp())
            ledList.addView(c); appear(c, idx++)
        }
    }
    private fun lotLedger(k: String) {
        val l = Store.lots[k] ?: return
        val es = Store.logs.filter { it.key == k }.reversed().sortedBy { it.t }
        var bal = l.qty - es.sumOf { delta(it) }
        val ly = vbox().apply { setPadding(dp(16), dp(8), dp(16), dp(8)) }
        fun line(a: String, b: String, c: String, d: String, hdr: Boolean) {
            val r = hbox().apply { setPadding(0, dp(7), 0, dp(7)) }
            r.addView(tv(a, if (hdr) 11f else 12f, hdr, if (hdr) SUB else TXT), lp(0, -2).apply { weight = 1f })
            r.addView(tv(b, 12f, hdr, if (hdr) SUB else GREEN).apply { gravity = Gravity.END }, lp(dp(46), -2))
            r.addView(tv(c, 12f, hdr, if (hdr) SUB else ORANGE).apply { gravity = Gravity.END }, lp(dp(46), -2))
            r.addView(tv(d, 12f, true, if (hdr) SUB else BLUE).apply { gravity = Gravity.END }, lp(dp(52), -2))
            if (ly.childCount > 0) ly.addView(divider())
            ly.addView(r)
        }
        line("Date", "IN", "OUT", "Balance", true)
        if (bal != 0) line("Opening", "", "", bal.toString(), false)
        for (e in es) {
            val d = delta(e); bal += d
            line(fd(e.t) + (if (e.type == "ADJ") " ≈" else ""), if (d > 0) "+$d" else "", if (d < 0) "${-d}" else "", bal.toString(), false)
        }
        if (es.isEmpty()) ly.addView(tv("Is lot ki abhi koi entry nahi.", 12f, false, SUB))
        AlertDialog.Builder(this)
            .setTitle("📒 ${prodShort(l.product)} | ${l.width}\n${numStr(l.len)}m · ${numStr(l.nw)}kg/box · ab: ${l.qty} box")
            .setView(ScrollView(this).apply { addView(ly) }).setPositiveButton("Close", null).show()
    }

    /* ---------- HISTORY ---------- */
    private fun renderHist() {
        histChips.removeAllViews()
        listOf("" to "Sab", "IN" to "IN", "OUT" to "OUT", "ADJ" to "Adjust").forEach { (k, l) ->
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
    private fun renderMore() {
        moreCol.removeAllViews()
        moreCol.addView(tv("More", 22f, true).apply { setPadding(dp(4), 0, 0, dp(12)) })
        val c0 = card()
        addRow(c0, action("📥", "Google Sheet se import", "Link ke through dono tabs ka stock") { importFromSheet() })
        addRow(c0, action("🔗", "Sheet link / tab settings", "Link aur tab ke naam yahan daalo") { sheetSettings() })
        addRow(c0, action("📄", "CSV file se import", "Sheet se download ki hui CSV") { csvOpener.launch(arrayOf("*/*")) })
        moreCol.addView(c0)
        val c1 = card()
        addRow(c1, action("📊", "Excel Report (.xlsx)", "Summary, Stock, Ledger aur Movement, Share ya Save") { reportDialog() })
        addRow(c1, action("✏", "Manual IN", "Box khud add karo") { manualIn() })
        addRow(c1, action("✏", "Manual OUT", "Lot chuno aur box nikalo") { manualOut() })
        moreCol.addView(c1)
        val c2 = card()
        addRow(c2, action("💾", "Backup lo", "Poora data file mein save karo") {
            pending = Store.dump().toByteArray(); saver.launch("ncbox_backup_" + SimpleDateFormat("yyyyMMdd", Locale.US).format(Date()) + ".json")
        })
        addRow(c2, action("♻", "Restore karo", "Backup file se data wapas lao") { opener.launch(arrayOf("*/*")) })
        addRow(c2, action("↩", "Last entry undo", "Aakhri IN/OUT wapas lo") { undo() })
        moreCol.addView(c2)
        val c3 = card()
        addRow(c3, action("🗑", "Sab data delete", "Stock aur history dono hat jayenge") {
            confirm("SAB data (stock + history) delete ho jayega. Pakka?") { Store.lots.clear(); Store.logs.clear(); Store.save(); refresh(); toast("Sab delete ho gaya") }
        })
        moreCol.addView(c3)
        moreCol.addView(tv("NC Box Stock v1.2  ·  Data sirf is phone mein save hota hai, isliye backup lete rehna.", 12f, false, SUB).apply { setPadding(dp(4), dp(6), dp(4), 0) })
        for (i in 0 until moreCol.childCount) appear(moreCol.getChildAt(i), i)
    }

    /* ---------- SHEET IMPORT ---------- */
    private fun sheetSettings() {
        form("Google Sheet settings",
            listOf(Fld("link", "Sheet ka link (Anyone with link → Viewer)", 2),
                Fld("tabs", "Tab names comma se (Thermal Gloss,Thermal Matt)", 2)),
            mapOf("link" to Store.sheet, "tabs" to Store.tabs)) { m ->
            val id = sheetIdOf(m["link"] ?: "")
            if (id.isEmpty()) { toast("Sheet ka sahi link daalo"); return@form false }
            Store.sheet = m["link"] ?: ""
            Store.tabs = (m["tabs"] ?: "").ifEmpty { "Thermal Gloss,Thermal Matt" }
            toast("Save ho gaya ✔"); refresh(); true
        }
    }
    private fun fetchTab(id: String, tab: String): String {
        val u = "https://docs.google.com/spreadsheets/d/$id/gviz/tq?tqx=out:csv&headers=1&sheet=" + URLEncoder.encode(tab, "UTF-8")
        val c = URL(u).openConnection() as HttpURLConnection
        c.connectTimeout = 15000; c.readTimeout = 20000; c.instanceFollowRedirects = true
        val code = c.responseCode
        if (code != 200) throw Exception("HTTP $code (sheet public hai? tab ka naam sahi hai?)")
        val txt = c.inputStream.bufferedReader().use { it.readText() }
        if (txt.trimStart().startsWith("<")) throw Exception("Sheet public nahi hai (Anyone with the link → Viewer karo)")
        return txt
    }
    private fun importFromSheet() {
        val id = sheetIdOf(Store.sheet)
        if (id.isEmpty()) { toast("Pehle Sheet ka link daalo"); sheetSettings(); return }
        val tabs = Store.tabs.split(",").map { it.trim() }.filter { it.isNotEmpty() }
        showLoading("Sheet se data la raha hoon...")
        Thread {
            try {
                val all = ArrayList<SheetLot>(); val notes = ArrayList<String>()
                for (t in tabs) {
                    val l = lotsFromCsv(fetchTab(id, t), t)
                    notes.add("$t: ${l.size} lots"); all.addAll(l)
                }
                val merged = mergeLots(all)
                runOnUiThread {
                    hideLoading()
                    if (merged.isEmpty()) errorDialog("Sheet mein koi valid row nahi mili.\n" + notes.joinToString("\n") + "\n\nTab ke naam check karo.")
                    else askImport(merged)
                }
            } catch (e: Exception) {
                runOnUiThread { hideLoading(); errorDialog("Import nahi hua: ${e.message}\n\nCheck karo:\n• Sheet 'Anyone with the link → Viewer' hai\n• Tab ke naam sahi hain\n• Internet on hai") }
            }
        }.start()
    }
    private fun askImport(l: List<SheetLot>) {
        val boxes = l.sumOf { it.qty }
        val gl = l.filter { it.product.contains("Gloss", true) }.sumOf { it.qty }
        val mt = l.filter { it.product.contains("Mat", true) }.sumOf { it.qty }
        val msg = "${l.size} lots mile, total $boxes box (Gloss $gl, Matt $mt).\n\nREPLACE: app ka stock bilkul sheet jaisa ho jayega (app mein kiye IN/OUT badal jayenge). Jo lots sheet mein nahi hain unke box 0 ho jayenge.\n\nSIRF NAYE: sirf wo lots judenge jo app mein abhi nahi hain.\n\nDono tarah ka change ledger mein 'Adjust' ki tarah dikhega."
        AlertDialog.Builder(this).setTitle("Import karein?").setMessage(msg)
            .setPositiveButton("REPLACE") { _, _ -> applyImport(l, true) }
            .setNegativeButton("SIRF NAYE") { _, _ -> applyImport(l, false) }
            .setNeutralButton("Cancel", null).show()
    }
    private fun applyImport(l: List<SheetLot>, replace: Boolean) {
        var changed = 0
        val newKeys = HashSet<String>()
        for (s in l) {
            newKeys.add(s.key)
            val ex = Store.lots[s.key]
            if (ex == null) {
                val nl = Lot(s.key, s.product, s.len, s.width, s.nw, s.qty)
                Store.lots[s.key] = nl
                Store.addLog("ADJ", nl, s.qty); changed++
            } else if (replace && ex.qty != s.qty) {
                val d = s.qty - ex.qty
                ex.qty = s.qty
                Store.addLog("ADJ", ex, d); changed++
            }
        }
        if (replace) {
            for (lt in Store.lots.values) {
                if (lt.key !in newKeys && lt.qty > 0) { val d = -lt.qty; lt.qty = 0; Store.addLog("ADJ", lt, d); changed++ }
            }
        }
        Store.save(); refresh(); feedback(true)
        toast(if (replace) "$changed lots update ho gaye ✔" else "$changed naye lots jude ✔")
    }

    /* ---------- EXCEL REPORT ---------- */
    private fun reportDialog() {
        val labels = listOf("Aaj", "Pichhle 7 din", "Is mahine", "Sab (poori history)")
        AlertDialog.Builder(this).setTitle("Ledger / movement report kis period ki?")
            .setItems(arrayOf("📅  Aaj", "🗓  Pichhle 7 din", "📆  Is mahine", "📚  Sab (poori history)")) { _, w ->
                makeReport(periodFrom(w), labels[w])
            }.show()
    }
    private fun makeReport(from: Long, label: String) {
        val bytes = try { Xl.build(reportSheets(from, label)) } catch (e: Exception) { toast("Report nahi ban payi"); return }
        val name = "NC_Box_Report_" + SimpleDateFormat("yyyyMMdd_HHmm", Locale.US).format(Date()) + ".xlsx"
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
        val ls = Store.lots.values.filter { it.qty > 0 }
            .sortedWith(compareBy<Lot>({ it.product }, { -(mm(it.width).toIntOrNull() ?: 0) }, { it.nw }))
        val mv = Store.logs.filter { it.t >= from }

        val sm = Xl.Sheet("Summary", listOf(28, 16, 12, 12))
        sm.add(2, "NOVACOAT - Box Stock Report")
        sm.add(0, "Period", label)
        sm.add(0, "Generated", fd(System.currentTimeMillis()))
        sm.add(0)
        sm.add(1, "Product", "Lots", "Boxes")
        ls.groupBy { it.product }.forEach { (p, v) -> sm.add(0, p, v.size, v.sumOf { it.qty }) }
        sm.add(1, "TOTAL", ls.size, ls.sumOf { it.qty })
        sm.add(0)
        sm.add(1, "Product", "Width", "Boxes")
        ls.groupBy { it.product + "|" + it.width }.forEach { (_, v) -> sm.add(0, v[0].product, v[0].width, v.sumOf { it.qty }) }
        sm.add(0)
        sm.add(1, "Movement ($label)", "Boxes")
        sm.add(0, "Stock IN", mv.filter { it.type == "IN" }.sumOf { it.n })
        sm.add(0, "Stock OUT", mv.filter { it.type == "OUT" }.sumOf { it.n })
        sm.add(0, "Adjust / Import (net)", mv.filter { it.type == "ADJ" }.sumOf { it.n })

        val st = Xl.Sheet("Stock", listOf(6, 16, 14, 14, 16, 10))
        st.add(1, "Sr", "Product", "Width", "Length (Mtr)", "Net Wt (Kg/box)", "Boxes")
        ls.forEachIndexed { i, l -> st.add(0, i + 1, l.product, l.width, l.len, l.nw, l.qty) }

        val lr = ledgerRows(from).sortedWith(compareBy<LRow>({ it.lot.product }, { -(mm(it.lot.width).toIntOrNull() ?: 0) }, { it.lot.nw }))
        val lg = Xl.Sheet("Ledger", listOf(16, 12, 14, 16, 10, 8, 8, 10))
        lg.add(1, "Product", "Width", "Length (Mtr)", "Net Wt (Kg/box)", "Opening", "IN", "OUT", "Closing")
        lr.forEach { lg.add(0, it.lot.product, it.lot.width, it.lot.len, it.lot.nw, it.open, it.inn, it.out, it.close) }
        lg.add(1, "TOTAL", "", "", "", lr.sumOf { it.open }, lr.sumOf { it.inn }, lr.sumOf { it.out }, lr.sumOf { it.close })

        val mo = Xl.Sheet("Movement", listOf(18, 8, 16, 14, 12, 14, 8))
        mo.add(1, "Date", "Type", "Product", "Width", "Length", "Net Wt", "Boxes")
        mv.forEach { mo.add(0, fd(it.t), it.type, it.product, it.width, it.len, it.nw, it.n) }
        return listOf(sm, st, lg, mo)
    }

    /* ---------- FORMS & DIALOGS ---------- */
    private fun form(title: String, fields: List<Fld>, init: Map<String, String>, ok: (Map<String, String>) -> Boolean) {
        val ly = vbox().apply { setPadding(dp(20), dp(8), dp(20), 0) }
        val e = LinkedHashMap<String, EditText>()
        for (fl in fields) {
            val x = EditText(this)
            x.hint = fl.hint; x.setText(init[fl.k] ?: "")
            x.inputType = when (fl.kind) {
                1 -> InputType.TYPE_CLASS_NUMBER or InputType.TYPE_NUMBER_FLAG_DECIMAL
                2 -> InputType.TYPE_CLASS_TEXT
                else -> InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_CAP_CHARACTERS
            }
            e[fl.k] = x; ly.addView(x)
        }
        val d = AlertDialog.Builder(this).setTitle(title).setView(ScrollView(this).apply { addView(ly) })
            .setPositiveButton("SAVE", null).setNegativeButton("Cancel", null).create()
        d.show()
        d.getButton(AlertDialog.BUTTON_POSITIVE).setOnClickListener {
            if (ok(e.mapValues { it.value.text.toString().trim() })) d.dismiss()
        }
    }
    private fun askNumber(title: String, def: Int, cb: (Int) -> Unit) {
        val e = EditText(this)
        e.inputType = InputType.TYPE_CLASS_NUMBER; e.setText(def.toString()); e.setSelection(e.text.length)
        val ly = vbox().apply { setPadding(dp(20), dp(8), dp(20), 0); addView(e) }
        AlertDialog.Builder(this).setTitle(title).setView(ly)
            .setPositiveButton("OK") { _, _ -> val n = e.text.toString().toIntOrNull() ?: 0; if (n > 0) cb(n) else toast("Sahi number daalo") }
            .setNegativeButton("Cancel", null).show()
    }
    private fun afterCommit(res: String, label: String, type: String): Boolean {
        when (res) {
            "ok" -> { feedback(true); toast("$label – $type ho gaya ✔"); refresh() }
            "short" -> toast("Stock mein itne box nahi hain")
            "none" -> toast("Ye lot stock mein nahi hai")
            else -> toast("Number sahi daalo")
        }
        return res == "ok"
    }
    private fun manualIn() {
        form("Manual IN",
            listOf(Fld("product", "PRODUCT (Thermal Gloss / Thermal Matt)", 2), Fld("width", "WIDTH (495/19.5)"),
                Fld("len", "LENGTH (MTR)", 1), Fld("nw", "NET WT (KG per box)", 1), Fld("n", "BOXES (kitne)", 1)),
            mapOf("product" to Store.defProd, "n" to "1")) { m ->
            val p = canon(m["product"] ?: "")
            val w = (m["width"] ?: "").replace(Regex("[\\s\"”'″]"), "").replace(',', '.')
            val len = (m["len"] ?: "").replace(',', '.').toDoubleOrNull() ?: 0.0
            val nw = r2((m["nw"] ?: "").replace(',', '.').toDoubleOrNull() ?: 0.0)
            val n = (m["n"] ?: "").replace(',', '.').toDoubleOrNull()?.toInt() ?: 0
            if (p.isEmpty() || w.isEmpty() || nw <= 0 || n <= 0) { toast("Product, Width, Net wt aur Boxes sahi bharo"); return@form false }
            val k = lotKey(p, len, w, nw)
            afterCommit(Store.commit("IN", k, n, Lot(k, p, len, w, nw, 0)), "${prodShort(p)} $w", "IN")
        }
    }
    private fun manualOut() {
        chooseLot(null) { lot ->
            askNumber("Kitne box nikalne hain? (stock: ${lot.qty})", 1) { n ->
                afterCommit(Store.commit("OUT", lot.key, n, null), "${prodShort(lot.product)} ${lot.width}", "OUT")
            }
        }
    }
    private fun lotDialog(k: String) {
        val l = Store.lots[k] ?: return
        val title = "${prodShort(l.product)} | ${l.width}\n${numStr(l.len)} m · ${numStr(l.nw)} kg/box · ${l.qty} box"
        AlertDialog.Builder(this).setTitle(title)
            .setItems(arrayOf("➕  Box add karo (IN)", "➖  Box nikalo (OUT)", "📒  Ledger dekho", "✏  Lot edit", "🗑  Lot delete")) { _, w ->
                when (w) {
                    0 -> askNumber("Kitne box add karne hain?", 1) { n -> afterCommit(Store.commit("IN", k, n, null), "${prodShort(l.product)} ${l.width}", "IN") }
                    1 -> askNumber("Kitne box nikalne hain? (stock: ${l.qty})", 1) { n -> afterCommit(Store.commit("OUT", k, n, null), "${prodShort(l.product)} ${l.width}", "OUT") }
                    2 -> lotLedger(k)
                    3 -> editLot(k)
                    else -> confirm("Ye lot delete karna hai?") { Store.lots.remove(k); Store.save(); refresh() }
                }
            }.show()
    }
    private fun editLot(k: String) {
        val l = Store.lots[k] ?: return
        form("Lot edit",
            listOf(Fld("product", "PRODUCT", 2), Fld("width", "WIDTH"), Fld("len", "LENGTH (MTR)", 1),
                Fld("nw", "NET WT (KG per box)", 1), Fld("qty", "BOXES (stock mein)", 1)),
            mapOf("product" to l.product, "width" to l.width, "len" to numStr(l.len), "nw" to numStr(l.nw), "qty" to l.qty.toString())) { m ->
            val p = canon(m["product"] ?: "")
            val w = (m["width"] ?: "").replace(Regex("[\\s\"”'″]"), "").replace(',', '.')
            val len = (m["len"] ?: "").replace(',', '.').toDoubleOrNull() ?: 0.0
            val nw = r2((m["nw"] ?: "").replace(',', '.').toDoubleOrNull() ?: 0.0)
            val q = (m["qty"] ?: "").replace(',', '.').toDoubleOrNull()?.toInt() ?: -1
            if (p.isEmpty() || w.isEmpty() || nw <= 0 || q < 0) { toast("Values sahi bharo"); return@form false }
            val nk = lotKey(p, len, w, nw)
            if (nk != k && Store.lots.containsKey(nk)) { toast("Ye lot pehle se hai"); return@form false }
            if (nk != k) { Store.lots.remove(k); l.key = nk; Store.lots[nk] = l; for (e in Store.logs) if (e.key == k) e.key = nk }
            val dq = q - l.qty
            l.product = p; l.width = w; l.len = len; l.nw = nw; l.qty = q
            if (dq != 0) Store.addLog("ADJ", l, dq)
            Store.save(); refresh(); toast("Update ho gaya"); true
        }
    }
    private fun undo() {
        if (Store.logs.isEmpty()) { toast("Undo ke liye kuch nahi"); return }
        val l = Store.logs[0]
        confirm("Undo: ${l.type} – ${prodShort(l.product)} ${l.width} (${l.n} box) ?") { Store.undo(); refresh(); toast("Undo ho gaya") }
    }
}
