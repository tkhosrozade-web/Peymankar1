package com.example.gridmaterials

import android.content.Context
import android.net.Uri
import android.os.Bundle
import androidx.activity.ComponentActivity
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.animation.AnimatedVisibility
import androidx.compose.foundation.BorderStroke
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.horizontalScroll
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.layout.width
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.itemsIndexed
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.material.icons.Icons
import androidx.compose.material.icons.automirrored.filled.ListAlt
import androidx.compose.material.icons.filled.Add
import androidx.compose.material.icons.filled.Bolt
import androidx.compose.material.icons.filled.Delete
import androidx.compose.material.icons.filled.Download
import androidx.compose.material.icons.filled.Edit
import androidx.compose.material.icons.filled.ExpandLess
import androidx.compose.material.icons.filled.ExpandMore
import androidx.compose.material.icons.filled.Outbox
import androidx.compose.material.icons.filled.Remove
import androidx.compose.material.icons.filled.UploadFile
import androidx.compose.material3.AlertDialog
import androidx.compose.material3.Button
import androidx.compose.material3.ButtonDefaults
import androidx.compose.material3.Card
import androidx.compose.material3.CardDefaults
import androidx.compose.material3.ExperimentalMaterial3Api
import androidx.compose.material3.FilterChip
import androidx.compose.material3.FilterChipDefaults
import androidx.compose.material3.Icon
import androidx.compose.material3.IconButton
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.NavigationBar
import androidx.compose.material3.NavigationBarItem
import androidx.compose.material3.NavigationBarItemDefaults
import androidx.compose.material3.OutlinedButton
import androidx.compose.material3.OutlinedTextField
import androidx.compose.material3.Scaffold
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.material3.TopAppBar
import androidx.compose.material3.TopAppBarDefaults
import androidx.compose.material3.lightColorScheme
import androidx.compose.runtime.Composable
import androidx.compose.runtime.CompositionLocalProvider
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateListOf
import androidx.compose.runtime.mutableStateMapOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.platform.LocalLayoutDirection
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.Dp
import androidx.compose.ui.unit.LayoutDirection
import androidx.compose.ui.unit.dp
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.text.DecimalFormat
import java.text.NumberFormat
import java.util.Locale
import java.util.UUID

// پالت رنگی آبی و زرد
private val BluePrimary = Color(0xFF0D47A1)
private val OnBluePrimary = Color(0xFFFFFFFF)
private val BlueContainer = Color(0xFFE3F2FD)
private val OnBlueContainer = Color(0xFF0A2E66)
private val GridBorderColor = Color(0xFF90CAF9)
private val GridHeaderBg = Color(0xFF1565C0)
private val GridStripeBg = Color(0xFFF7FAFF)

private val YellowAccent = Color(0xFFFBC02D)
private val OnYellowAccent = Color(0xFF1A1A1A)
private val YellowContainer = Color(0xFFFFF8E1)
private val OnYellowContainer = Color(0xFF4E3400)

private val AppBackground = Color(0xFFF4F7FB)
private val SurfaceCardBlue = Color(0xFFEDF4FF)

private val BlueYellowColorScheme = lightColorScheme(
    primary = BluePrimary,
    onPrimary = OnBluePrimary,
    primaryContainer = BlueContainer,
    onPrimaryContainer = OnBlueContainer,
    secondary = YellowAccent,
    onSecondary = OnYellowAccent,
    secondaryContainer = YellowContainer,
    onSecondaryContainer = OnYellowContainer,
    background = AppBackground,
    onBackground = OnBlueContainer,
    surface = Color.White,
    onSurface = OnBlueContainer,
    surfaceVariant = SurfaceCardBlue,
    onSurfaceVariant = OnBlueContainer
)

// ردیف اکسل ۵ ستونه قیمت: [0] ردیف، [1] کد کالا، [2] نام کالا، [3] واحد، [4] قیمت
data class PriceCatalogRow(
    val id: String = UUID.randomUUID().toString(),
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val unit: String,
    val price: Double
)

// قلم داخلی هر ترانس یا آرایش خط (از اکسل ۴ ستونه: ردیف، کد کالا، نام کالا، تعداد)
data class GroupEditableItem(
    val id: String = UUID.randomUUID().toString(),
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val qty: Double,
    val unit: String = "عدد",
    val unitPrice: Double = 0.0
)

// سطر ماتریس خروجی نهایی: ۳ ستون اول + مقادیر به ازای هر ستون ترانس/آرایش
data class MatrixExportRow(
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val unitPrice: Double,
    val qtyByGroup: Map<String, Double>
)

private enum class ImportMode {
    NONE,
    PRICE_5COL,
    TRANSFORMER_4COL,
    LINE_4COL
}

private object DefaultGroupNames {
    val transformers = listOf(
        "ترانس 10",
        "ترانس 15",
        "ترانس 25,1",
        "ترانس 25",
        "ترانس 50",
        "ترانس 75",
        "ترانس 100",
        "ترانس 125",
        "ترانس 160",
        "ترانس 200",
        "ترانس 250",
        "ترانس 315"
    )
    val lineArrangements = listOf("1F", "2F", "3F", "T")
}

private fun parseCleanDouble(raw: String, defaultValue: Double): Double {
    val cleaned = raw.trim()
        .replace("٬", "")
        .replace(",", ".")
    return cleaned.toDoubleOrNull() ?: defaultValue
}

private fun parseCleanPrice(raw: String): Double {
    val cleaned = raw.trim()
        .replace("٬", "")
        .replace(",", "")
    return cleaned.toDoubleOrNull() ?: 0.0
}

// خواندن اکسل ۵ ستونه قیمت: ردیف، کد کالا، نام کالا، واحد، قیمت
private fun parseFiveColPriceExcel(context: Context, uri: Uri): Result<List<PriceCatalogRow>> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("فایل اکسل قیمت باز نشد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val sheet = wb.getSheetAt(0)
                val formatter = DataFormatter()
                val result = mutableListOf<PriceCatalogRow>()

                for (r in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(r) ?: continue
                    val rowNum = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val name = formatter.formatCellValue(row.getCell(2)).trim()
                    val unit = formatter.formatCellValue(row.getCell(3)).trim().ifEmpty { "عدد" }
                    val price = parseCleanPrice(formatter.formatCellValue(row.getCell(4)))

                    if (rowNum.isEmpty() && code.isEmpty() && name.isEmpty()) continue

                    result.add(
                        PriceCatalogRow(
                            rowNumber = rowNum.ifEmpty { r.toString() },
                            itemCode = code.ifEmpty { "-" },
                            itemName = name.ifEmpty { code.ifEmpty { "قلم ${result.size + 1}" } },
                            unit = unit,
                            price = price
                        )
                    )
                }
                result
            }
        }
    }
}

// خواندن اکسل ۴ ستونه ترانس یا آرایش خط: ردیف، کد کالا، نام کالا، تعداد
private fun parseFourColGroupExcel(
    context: Context,
    uri: Uri,
    priceLookup: Map<String, PriceCatalogRow>
): Result<List<GroupEditableItem>> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("فایل اکسل ۴ ستونه باز نشد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val sheet = wb.getSheetAt(0)
                val formatter = DataFormatter()
                val result = mutableListOf<GroupEditableItem>()

                for (r in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(r) ?: continue
                    val rowNum = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val name = formatter.formatCellValue(row.getCell(2)).trim()
                    val qty = parseCleanDouble(formatter.formatCellValue(row.getCell(3)), 0.0)

                    if (rowNum.isEmpty() && code.isEmpty() && name.isEmpty()) continue

                    val matchedPrice = priceLookup[name.lowercase(Locale.ROOT)]
                        ?: if (code.isNotEmpty()) priceLookup[code.lowercase(Locale.ROOT)] else null

                    result.add(
                        GroupEditableItem(
                            rowNumber = rowNum.ifEmpty { r.toString() },
                            itemCode = code.ifEmpty { matchedPrice?.itemCode ?: "-" },
                            itemName = name.ifEmpty { code.ifEmpty { "قلم ${result.size + 1}" } },
                            qty = qty,
                            unit = matchedPrice?.unit ?: "عدد",
                            unitPrice = matchedPrice?.price ?: 0.0
                        )
                    )
                }
                result
            }
        }
    }
}

// ساخت ماتریس خروجی نهایی: ۳ ستون اول (ردیف، کد کالا، نام کالا) + ستون‌های همه ترانس‌ها و آرایش‌ها
private fun buildExportMatrix(
    orderedGroupColumns: List<String>,
    transformerMap: Map<String, List<GroupEditableItem>>,
    lineMap: Map<String, List<GroupEditableItem>>,
    priceLookup: Map<String, PriceCatalogRow>
): List<MatrixExportRow> {
    val allGroups: Map<String, List<GroupEditableItem>> = buildMap {
        putAll(transformerMap)
        putAll(lineMap)
    }

    val orderKeys = mutableListOf<String>()
    val seen = linkedSetOf<String>()

    fun addRowKeys(item: GroupEditableItem) {
        val key = "${item.itemCode.trim()}||${item.itemName.trim()}"
        if (seen.add(key)) {
            orderKeys.add(key)
        }
    }

    orderedGroupColumns.forEach { gName ->
        allGroups[gName].orEmpty().forEach { addRowKeys(it) }
    }

    val matrixRows = mutableListOf<MatrixExportRow>()
    orderKeys.forEachIndexed { index, key ->
        val parts = key.split("||", limit = 2)
        val code = parts.getOrElse(0) { "-" }
        val name = parts.getOrElse(1) { "-" }

        val qtyMap = linkedMapOf<String, Double>()
        orderedGroupColumns.forEach { gName ->
            val sumQty = allGroups[gName].orEmpty()
                .filter { it.itemCode.trim() == code && it.itemName.trim() == name }
                .sumOf { it.qty }
            qtyMap[gName] = sumQty
        }

        val priceObj = priceLookup[name.lowercase(Locale.ROOT)]
            ?: priceLookup[code.lowercase(Locale.ROOT)]

        matrixRows.add(
            MatrixExportRow(
                rowNumber = (index + 1).toString(),
                itemCode = code,
                itemName = name,
                unitPrice = priceObj?.price ?: 0.0,
                qtyByGroup = qtyMap
            )
        )
    }
    return matrixRows
}

// نوشتن فایل واقعی .xlsx برای خروجی ماتریسی
private fun writeMatrixWorkbookToUri(
    context: Context,
    uri: Uri,
    groupColumns: List<String>,
    rows: List<MatrixExportRow>
): Result<Unit> {
    return runCatching {
        val outStream = context.contentResolver.openOutputStream(uri)
            ?: error("امکان ایجاد فایل خروجی اکسل وجود ندارد.")

        outStream.use { stream ->
            XSSFWorkbook().use { wb ->
                val sheet = wb.createSheet("خروجی ترانس و آرایش")

                // ردیف اول: ردیف، کد کالا، نام کالا + نام همه ترانس‌ها و آرایش‌ها
                val header = sheet.createRow(0)
                header.createCell(0).setCellValue("ردیف")
                header.createCell(1).setCellValue("کد کالا")
                header.createCell(2).setCellValue("نام کالا")
                groupColumns.forEachIndexed { idx, colName ->
                    header.createCell(3 + idx).setCellValue(colName)
                }

                // ردیف‌های کالا و تعداد در هر ترانس یا آرایش
                rows.forEachIndexed { rIdx, mRow ->
                    val excelRow = sheet.createRow(rIdx + 1)
                    excelRow.createCell(0).setCellValue((rIdx + 1).toDouble())
                    excelRow.createCell(1).setCellValue(mRow.itemCode)
                    excelRow.createCell(2).setCellValue(mRow.itemName)
                    groupColumns.forEachIndexed { cIdx, colName ->
                        val q = mRow.qtyByGroup[colName] ?: 0.0
                        excelRow.createCell(3 + cIdx).setCellValue(q)
                    }
                }

                wb.write(stream)
            }
        }
    }
}

private fun formatToman(value: Double): String {
    val nf = NumberFormat.getNumberInstance(Locale.US)
    nf.maximumFractionDigits = 0
    return nf.format(value)
}

private fun formatQty(value: Double): String {
    val df = DecimalFormat("#.##")
    return df.format(value)
}

class MainActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent {
            CompositionLocalProvider(LocalLayoutDirection provides LayoutDirection.Rtl) {
                MaterialTheme(colorScheme = BlueYellowColorScheme) {
                    GridEstimationApp()
                }
            }
        }
    }
}

@OptIn(ExperimentalMaterial3Api::class)
@Composable
fun GridEstimationApp() {
    val context = LocalContext.current

    var currentPage by remember { mutableIntStateOf(3) }

    var transOpen by remember { mutableStateOf(true) }
    var lineOpen by remember { mutableStateOf(true) }

    // اکسل ۵ ستونه قیمت‌ها
    val priceCatalog = remember { mutableStateListOf<PriceCatalogRow>() }
    var priceFileLabel by remember { mutableStateOf("اکسل ۵ ستونه قیمت انتخاب نشده است") }
    var statusMessage by remember { mutableStateOf<String?>(null) }

    // لیست ترانس‌ها و آرایش‌های خط در همان صفحه ۴
    val transformerNames = remember { mutableStateListOf<String>().apply { addAll(DefaultGroupNames.transformers) } }
    val lineNames = remember { mutableStateListOf<String>().apply { addAll(DefaultGroupNames.lineArrangements) } }

    // اقلام داخلی هر ترانس و هر آرایش خط
    val transformerItemsMap = remember { mutableStateMapOf<String, MutableList<GroupEditableItem>>() }
    val lineItemsMap = remember { mutableStateMapOf<String, MutableList<GroupEditableItem>>() }

    var importMode by remember { mutableStateOf(ImportMode.NONE) }
    var selectedGroupFor4Col by remember { mutableStateOf(DefaultGroupNames.transformers.first()) }
    var apply4ColToAllTransformers by remember { mutableStateOf(false) }

    val priceLookup: Map<String, PriceCatalogRow> = remember(priceCatalog.size, priceCatalog.toList()) {
        buildMap {
            priceCatalog.forEach { p ->
                put(p.itemName.trim().lowercase(Locale.ROOT), p)
                if (p.itemCode.isNotBlank() && p.itemCode != "-") {
                    put(p.itemCode.trim().lowercase(Locale.ROOT), p)
                }
            }
        }
    }

    val allGroupColumns: List<String> = remember(transformerNames.toList(), lineNames.toList()) {
        transformerNames + lineNames
    }

    val exportMatrixRows: List<MatrixExportRow> = remember(
        allGroupColumns,
        transformerItemsMap.entries.map { it.key to it.value.toList() },
        lineItemsMap.entries.map { it.key to it.value.toList() },
        priceLookup
    ) {
        buildExportMatrix(
            orderedGroupColumns = allGroupColumns,
            transformerMap = transformerItemsMap.mapValues { it.value.toList() },
            lineMap = lineItemsMap.mapValues { it.value.toList() },
            priceLookup = priceLookup
        )
    }

    val totalEstimatedAmount: Double = remember(exportMatrixRows) {
        exportMatrixRows.sumOf { row ->
            val totalQtyInAllGroups = row.qtyByGroup.values.sum()
            totalQtyInAllGroups * row.unitPrice
        }
    }

    val pickExcelLauncher = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.GetContent()
    ) { uri: Uri? ->
        if (uri != null) {
            when (importMode) {
                ImportMode.PRICE_5COL -> {
                    parseFiveColPriceExcel(context, uri)
                        .onSuccess { rows ->
                            priceCatalog.clear()
                            priceCatalog.addAll(rows)
                            priceFileLabel = uri.lastPathSegment ?: "prices.xlsx"

                            // به‌روزرسانی قیمت در اقلام ثبت‌شده ترانس‌ها و آرایش‌ها
                            val lookup = buildMap {
                                rows.forEach { p ->
                                    put(p.itemName.trim().lowercase(Locale.ROOT), p)
                                    if (p.itemCode.isNotBlank() && p.itemCode != "-") {
                                        put(p.itemCode.trim().lowercase(Locale.ROOT), p)
                                    }
                                }
                            }
                            transformerItemsMap.values.forEach { list ->
                                for (i in list.indices) {
                                    val match = lookup[list[i].itemName.trim().lowercase(Locale.ROOT)]
                                        ?: lookup[list[i].itemCode.trim().lowercase(Locale.ROOT)]
                                    if (match != null) {
                                        list[i] = list[i].copy(unit = match.unit, unitPrice = match.price)
                                    }
                                }
                            }
                            lineItemsMap.values.forEach { list ->
                                for (i in list.indices) {
                                    val match = lookup[list[i].itemName.trim().lowercase(Locale.ROOT)]
                                        ?: lookup[list[i].itemCode.trim().lowercase(Locale.ROOT)]
                                    if (match != null) {
                                        list[i] = list[i].copy(unit = match.unit, unitPrice = match.price)
                                    }
                                }
                            }
                            statusMessage = "اکسل ۵ ستونه قیمت با ${rows.size} قلم وارد شد."
                        }
                        .onFailure { err ->
                            statusMessage = "خطا در اکسل قیمت: ${err.message}"
                        }
                }

                ImportMode.TRANSFORMER_4COL -> {
                    parseFourColGroupExcel(context, uri, priceLookup)
                        .onSuccess { rows ->
                            if (apply4ColToAllTransformers) {
                                transformerNames.forEach { tName ->
                                    transformerItemsMap[tName] = mutableStateListOf<GroupEditableItem>().apply {
                                        addAll(rows.map { it.copy(id = UUID.randomUUID().toString()) })
                                    }
                                }
                                statusMessage = "اکسل ۴ ستونه (${rows.size} قلم) برای همه ترانس‌ها وارد شد."
                            } else {
                                transformerItemsMap[selectedGroupFor4Col] =
                                    mutableStateListOf<GroupEditableItem>().apply {
                                        addAll(rows)
                                    }
                                statusMessage = "اکسل ۴ ستونه (${rows.size} قلم) برای «$selectedGroupFor4Col» وارد شد."
                            }
                        }
                        .onFailure { err ->
                            statusMessage = "خطا در اکسل ۴ ستونه ترانس: ${err.message}"
                        }
                }

                ImportMode.LINE_4COL -> {
                    parseFourColGroupExcel(context, uri, priceLookup)
                        .onSuccess { rows ->
                            lineItemsMap[selectedGroupFor4Col] =
                                mutableStateListOf<GroupEditableItem>().apply {
                                    addAll(rows)
                                }
                            statusMessage = "اکسل ۴ ستونه (${rows.size} قلم) برای آرایش خط «$selectedGroupFor4Col» وارد شد."
                        }
                        .onFailure { err ->
                            statusMessage = "خطا در اکسل ۴ ستونه آرایش خط: ${err.message}"
                        }
                }

                ImportMode.NONE -> Unit
            }
        }
        importMode = ImportMode.NONE
    }

    val createExportExcelLauncher = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.CreateDocument("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    ) { outUri: Uri? ->
        if (outUri != null) {
            writeMatrixWorkbookToUri(context, outUri, allGroupColumns, exportMatrixRows)
                .onSuccess {
                    statusMessage = "فایل خروجی اکسل شامل ${exportMatrixRows.size} کالا و ${allGroupColumns.size} ستون ترانس/آرایش ذخیره شد."
                }
                .onFailure { err ->
                    statusMessage = "خطا در ذخیره خروجی اکسل: ${err.message}"
                }
        }
    }

    fun updateCatalogPrice(id: String, newPrice: Double) {
        val safePrice = if (newPrice < 0.0) 0.0 else newPrice
        val idx = priceCatalog.indexOfFirst { it.id == id }
        if (idx >= 0) {
            val updated = priceCatalog[idx].copy(price = safePrice)
            priceCatalog[idx] = updated
            transformerItemsMap.values.forEach { list ->
                for (i in list.indices) {
                    if (list[i].itemName.equals(updated.itemName, ignoreCase = true)) {
                        list[i] = list[i].copy(unitPrice = safePrice)
                    }
                }
            }
            lineItemsMap.values.forEach { list ->
                for (i in list.indices) {
                    if (list[i].itemName.equals(updated.itemName, ignoreCase = true)) {
                        list[i] = list[i].copy(unitPrice = safePrice)
                    }
                }
            }
            statusMessage = "قیمت «${updated.itemName}» به ${formatToman(safePrice)} تومان تغییر یافت."
        }
    }

    fun adjustGroupItemQty(
        targetMap: MutableMap<String, MutableList<GroupEditableItem>>,
        groupName: String,
        itemId: String,
        delta: Double
    ) {
        val list = targetMap[groupName] ?: return
        val idx = list.indexOfFirst { it.id == itemId }
        if (idx >= 0) {
            val item = list[idx]
            val nextQty = (item.qty + delta).coerceAtLeast(0.0)
            list[idx] = item.copy(qty = nextQty)
        }
    }

    fun updateGroupItemDetails(
        targetMap: MutableMap<String, MutableList<GroupEditableItem>>,
        groupName: String,
        itemId: String,
        newQty: Double,
        newPrice: Double
    ) {
        val list = targetMap[groupName] ?: return
        val idx = list.indexOfFirst { it.id == itemId }
        if (idx >= 0) {
            val item = list[idx]
            list[idx] = item.copy(
                qty = newQty.coerceAtLeast(0.0),
                unitPrice = newPrice.coerceAtLeast(0.0)
            )
        }
    }

    fun addItemToGroup(
        targetMap: MutableMap<String, MutableList<GroupEditableItem>>,
        groupName: String,
        rowNum: String,
        code: String,
        name: String,
        qty: Double,
        price: Double
    ) {
        if (name.isBlank()) return
        val list = targetMap.getOrPut(groupName) { mutableStateListOf() }
        val matchedPrice = priceLookup[name.trim().lowercase(Locale.ROOT)]
        list.add(
            GroupEditableItem(
                rowNumber = rowNum.ifBlank { (list.size + 1).toString() },
                itemCode = code.ifBlank { matchedPrice?.itemCode ?: "-" },
                itemName = name.trim(),
                qty = qty.coerceAtLeast(0.0),
                unit = matchedPrice?.unit ?: "عدد",
                unitPrice = if (price > 0.0) price else (matchedPrice?.price ?: 0.0)
            )
        )
    }

    Scaffold(
        containerColor = MaterialTheme.colorScheme.background,
        topBar = {
            val title = when (currentPage) {
                0 -> "صفحه ۱: ترانس‌ها و آرایش خط"
                1 -> "صفحه ۲: ماتریس اکسل همه اقلام"
                2 -> "صفحه ۳: جدول قیمت‌ها (۵ ستونه)"
                else -> "صفحه ۴: مدیریت اکسل، ترانس و آرایش"
            }
            TopAppBar(
                title = { Text(title, fontWeight = FontWeight.Bold) },
                colors = TopAppBarDefaults.topAppBarColors(
                    containerColor = MaterialTheme.colorScheme.primary,
                    titleContentColor = MaterialTheme.colorScheme.onPrimary
                )
            )
        },
        bottomBar = {
            NavigationBar(
                containerColor = MaterialTheme.colorScheme.primaryContainer,
                contentColor = MaterialTheme.colorScheme.onPrimaryContainer
            ) {
                val navColors = NavigationBarItemDefaults.colors(
                    selectedIconColor = MaterialTheme.colorScheme.onSecondary,
                    selectedTextColor = MaterialTheme.colorScheme.primary,
                    indicatorColor = MaterialTheme.colorScheme.secondary,
                    unselectedIconColor = MaterialTheme.colorScheme.onPrimaryContainer,
                    unselectedTextColor = MaterialTheme.colorScheme.onPrimaryContainer
                )
                NavigationBarItem(
                    selected = currentPage == 0,
                    onClick = { currentPage = 0 },
                    icon = { Icon(Icons.Default.Bolt, contentDescription = null) },
                    label = { Text("۱") },
                    colors = navColors
                )
                NavigationBarItem(
                    selected = currentPage == 1,
                    onClick = { currentPage = 1 },
                    icon = { Icon(Icons.Default.Outbox, contentDescription = null) },
                    label = { Text("۲") },
                    colors = navColors
                )
                NavigationBarItem(
                    selected = currentPage == 2,
                    onClick = { currentPage = 2 },
                    icon = { Icon(Icons.AutoMirrored.Filled.ListAlt, contentDescription = null) },
                    label = { Text("۳") },
                    colors = navColors
                )
                NavigationBarItem(
                    selected = currentPage == 3,
                    onClick = { currentPage = 3 },
                    icon = { Icon(Icons.Default.UploadFile, contentDescription = null) },
                    label = { Text("۴") },
                    colors = navColors
                )
            }
        }
    ) { innerPadding ->
        Box(
            modifier = Modifier
                .fillMaxSize()
                .padding(innerPadding)
        ) {
            when (currentPage) {
                0 -> Page1GroupsSummary(
                    transOpen = transOpen,
                    onToggleTrans = { transOpen = !transOpen },
                    lineOpen = lineOpen,
                    onToggleLine = { lineOpen = !lineOpen },
                    transformerNames = transformerNames,
                    lineNames = lineNames,
                    transformerItemsMap = transformerItemsMap,
                    lineItemsMap = lineItemsMap,
                    onGoToPage4 = { currentPage = 3 }
                )

                1 -> MatrixExcelTableScreen(
                    title = "جدول ماتریسی ترانس‌ها و آرایش‌های خط",
                    groupColumns = allGroupColumns,
                    matrixRows = exportMatrixRows,
                    totalEstimatedAmount = totalEstimatedAmount,
                    onExportExcel = {
                        createExportExcelLauncher.launch("خروجی_ترانس_و_آرایش.xlsx")
                    }
                )

                2 -> PriceFiveColTableScreen(
                    priceFileLabel = priceFileLabel,
                    priceCatalog = priceCatalog,
                    onPickPriceExcel = {
                        importMode = ImportMode.PRICE_5COL
                        pickExcelLauncher.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onUpdatePrice = { id, p -> updateCatalogPrice(id, p) }
                )

                3 -> Page4UnifiedManagerScreen(
                    priceFileLabel = priceFileLabel,
                    statusMessage = statusMessage,
                    totalEstimatedAmount = totalEstimatedAmount,
                    priceCatalog = priceCatalog,
                    transformerNames = transformerNames,
                    lineNames = lineNames,
                    transformerItemsMap = transformerItemsMap,
                    lineItemsMap = lineItemsMap,
                    allGroupColumns = allGroupColumns,
                    exportMatrixRows = exportMatrixRows,
                    onTriggerPriceImport = {
                        importMode = ImportMode.PRICE_5COL
                        pickExcelLauncher.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onTriggerTransformer4ColImport = { targetTrans, allTrans ->
                        selectedGroupFor4Col = targetTrans
                        apply4ColToAllTransformers = allTrans
                        importMode = ImportMode.TRANSFORMER_4COL
                        pickExcelLauncher.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onTriggerLine4ColImport = { targetLine ->
                        selectedGroupFor4Col = targetLine
                        apply4ColToAllTransformers = false
                        importMode = ImportMode.LINE_4COL
                        pickExcelLauncher.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onAddLineName = { newLine ->
                        val clean = newLine.trim()
                        if (clean.isNotEmpty() && !lineNames.contains(clean)) {
                            lineNames.add(clean)
                            lineItemsMap.getOrPut(clean) { mutableStateListOf() }
                            statusMessage = "آرایش خط «$clean» به لیست اضافه شد."
                        }
                    },
                    onAdjustTransformerQty = { gName, itemId, delta ->
                        adjustGroupItemQty(transformerItemsMap, gName, itemId, delta)
                    },
                    onAdjustLineQty = { gName, itemId, delta ->
                        adjustGroupItemQty(lineItemsMap, gName, itemId, delta)
                    },
                    onEditTransformerItem = { gName, itemId, qty, price ->
                        updateGroupItemDetails(transformerItemsMap, gName, itemId, qty, price)
                    },
                    onEditLineItem = { gName, itemId, qty, price ->
                        updateGroupItemDetails(lineItemsMap, gName, itemId, qty, price)
                    },
                    onRemoveTransformerItem = { gName, itemId ->
                        transformerItemsMap[gName]?.removeAll { it.id == itemId }
                    },
                    onRemoveLineItem = { gName, itemId ->
                        lineItemsMap[gName]?.removeAll { it.id == itemId }
                    },
                    onAddTransformerItem = { gName, rNum, code, name, qty, price ->
                        addItemToGroup(transformerItemsMap, gName, rNum, code, name, qty, price)
                    },
                    onAddLineItem = { gName, rNum, code, name, qty, price ->
                        addItemToGroup(lineItemsMap, gName, rNum, code, name, qty, price)
                    },
                    onUpdateCatalogPrice = { id, p ->
                        updateCatalogPrice(id, p)
                    },
                    onExportMatrixExcel = {
                        createExportExcelLauncher.launch("خروجی_ترانس_و_آرایش.xlsx")
                    }
                )
            }
        }
    }
}

@Composable
private fun ExcelCell(
    text: String,
    width: Dp,
    bgColor: Color,
    textColor: Color,
    bold: Boolean = false,
    onClick: (() -> Unit)? = null
) {
    Box(
        modifier = Modifier
            .width(width)
            .height(42.dp)
            .background(bgColor)
            .border(0.7.dp, GridBorderColor)
            .then(if (onClick != null) Modifier.clickable(onClick = onClick) else Modifier)
            .padding(horizontal = 6.dp),
        contentAlignment = Alignment.CenterStart
    ) {
        Text(
            text = text,
            color = textColor,
            fontWeight = if (bold) FontWeight.Bold else FontWeight.Normal,
            style = MaterialTheme.typography.bodySmall,
            maxLines = 1,
            overflow = TextOverflow.Ellipsis
        )
    }
}

@Composable
private fun Page1GroupsSummary(
    transOpen: Boolean,
    onToggleTrans: () -> Unit,
    lineOpen: Boolean,
    onToggleLine: () -> Unit,
    transformerNames: List<String>,
    lineNames: List<String>,
    transformerItemsMap: Map<String, List<GroupEditableItem>>,
    lineItemsMap: Map<String, List<GroupEditableItem>>,
    onGoToPage4: () -> Unit
) {
    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(14.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        item {
            Card(
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondaryContainer),
                border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary),
                modifier = Modifier.fillMaxWidth()
            ) {
                Row(
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(12.dp),
                    horizontalArrangement = Arrangement.SpaceBetween,
                    verticalAlignment = Alignment.CenterVertically
                ) {
                    Text(
                        "برای وارد کردن اکسل و ویرایش اقلام ترانس و آرایش به صفحه ۴ بروید.",
                        style = MaterialTheme.typography.bodySmall,
                        color = MaterialTheme.colorScheme.onSecondaryContainer,
                        modifier = Modifier.weight(1f)
                    )
                    Button(
                        onClick = onGoToPage4,
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.secondary,
                            contentColor = MaterialTheme.colorScheme.onSecondary
                        )
                    ) {
                        Text("صفحه ۴", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }

        item {
            Card(
                modifier = Modifier.fillMaxWidth(),
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                border = BorderStroke(1.dp, MaterialTheme.colorScheme.primary)
            ) {
                Column(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .clickable(onClick = onToggleTrans)
                            .padding(14.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Text("ترانس‌ها (${transformerNames.size})", fontWeight = FontWeight.Bold, color = MaterialTheme.colorScheme.primary)
                        Icon(if (transOpen) Icons.Default.ExpandLess else Icons.Default.ExpandMore, contentDescription = null)
                    }
                    AnimatedVisibility(visible = transOpen) {
                        Column(modifier = Modifier.padding(start = 14.dp, end = 14.dp, bottom = 14.dp), verticalArrangement = Arrangement.spacedBy(6.dp)) {
                            transformerNames.forEach { tName ->
                                val cnt = transformerItemsMap[tName]?.size ?: 0
                                OutlinedButton(onClick = onGoToPage4, modifier = Modifier.fillMaxWidth()) {
                                    Text("$tName ($cnt قلم)")
                                }
                            }
                        }
                    }
                }
            }
        }

        item {
            Card(
                modifier = Modifier.fillMaxWidth(),
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                border = BorderStroke(1.dp, MaterialTheme.colorScheme.primary)
            ) {
                Column(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .clickable(onClick = onToggleLine)
                            .padding(14.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Text("آرایش خط (${lineNames.size})", fontWeight = FontWeight.Bold, color = MaterialTheme.colorScheme.primary)
                        Icon(if (lineOpen) Icons.Default.ExpandLess else Icons.Default.ExpandMore, contentDescription = null)
                    }
                    AnimatedVisibility(visible = lineOpen) {
                        Column(modifier = Modifier.padding(start = 14.dp, end = 14.dp, bottom = 14.dp), verticalArrangement = Arrangement.spacedBy(6.dp)) {
                            lineNames.forEach { lName ->
                                val cnt = lineItemsMap[lName]?.size ?: 0
                                OutlinedButton(onClick = onGoToPage4, modifier = Modifier.fillMaxWidth()) {
                                    Text("آرایش $lName ($cnt قلم)")
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun MatrixExcelTableScreen(
    title: String,
    groupColumns: List<String>,
    matrixRows: List<MatrixExportRow>,
    totalEstimatedAmount: Double,
    onExportExcel: () -> Unit
) {
    val hScroll = rememberScrollState()

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.SpaceBetween,
            verticalAlignment = Alignment.CenterVertically
        ) {
            Text(title, fontWeight = FontWeight.Bold, color = MaterialTheme.colorScheme.primary, modifier = Modifier.weight(1f))
            Button(
                onClick = onExportExcel,
                colors = ButtonDefaults.buttonColors(
                    containerColor = MaterialTheme.colorScheme.secondary,
                    contentColor = MaterialTheme.colorScheme.onSecondary
                )
            ) {
                Icon(Icons.Default.Download, contentDescription = null, modifier = Modifier.size(18.dp))
                Spacer(modifier = Modifier.width(6.dp))
                Text("خروجی اکسل", fontWeight = FontWeight.Bold)
            }
        }

        Card(
            colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondaryContainer),
            border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary),
            modifier = Modifier.fillMaxWidth()
        ) {
            Text(
                text = "جمع برآورد کل: ${formatToman(totalEstimatedAmount)} تومان | تعداد اقلام: ${matrixRows.size}",
                modifier = Modifier.padding(10.dp),
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.onSecondaryContainer,
                style = MaterialTheme.typography.bodySmall
            )
        }

        Box(
            modifier = Modifier
                .weight(1f)
                .fillMaxWidth()
                .border(1.dp, MaterialTheme.colorScheme.primary)
                .background(Color.White)
                .horizontalScroll(hScroll)
        ) {
            LazyColumn {
                item {
                    Row {
                        ExcelCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                        groupColumns.forEach { gCol ->
                            ExcelCell(gCol, 95.dp, GridHeaderBg, Color.White, bold = true)
                        }
                    }
                }

                itemsIndexed(matrixRows) { idx, row ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    Row {
                        ExcelCell(row.rowNumber, 55.dp, BlueContainer, OnBlueContainer, bold = true)
                        ExcelCell(row.itemCode, 100.dp, bg, OnBlueContainer)
                        ExcelCell(row.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                        groupColumns.forEach { gCol ->
                            val q = row.qtyByGroup[gCol] ?: 0.0
                            ExcelCell(
                                text = formatQty(q),
                                width = 95.dp,
                                bgColor = if (q > 0.0) YellowContainer else bg,
                                textColor = OnBlueContainer,
                                bold = q > 0.0
                            )
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun PriceFiveColTableScreen(
    priceFileLabel: String,
    priceCatalog: List<PriceCatalogRow>,
    onPickPriceExcel: () -> Unit,
    onUpdatePrice: (String, Double) -> Unit
) {
    val hScroll = rememberScrollState()
    var editingRow by remember { mutableStateOf<PriceCatalogRow?>(null) }
    var priceInput by remember { mutableStateOf("") }

    if (editingRow != null) {
        val cur = editingRow!!
        AlertDialog(
            onDismissRequest = { editingRow = null },
            title = { Text("تغییر قیمت: ${cur.itemName}", fontWeight = FontWeight.Bold) },
            text = {
                OutlinedTextField(
                    value = priceInput,
                    onValueChange = { priceInput = it },
                    label = { Text("قیمت جدید (تومان)") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                    singleLine = true
                )
            },
            confirmButton = {
                Button(onClick = {
                    onUpdatePrice(cur.id, parseCleanPrice(priceInput))
                    editingRow = null
                }) { Text("ذخیره") }
            },
            dismissButton = {
                TextButton(onClick = { editingRow = null }) { Text("انصراف") }
            }
        )
    }

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        Button(
            onClick = onPickPriceExcel,
            modifier = Modifier.fillMaxWidth(),
            colors = ButtonDefaults.buttonColors(
                containerColor = MaterialTheme.colorScheme.secondary,
                contentColor = MaterialTheme.colorScheme.onSecondary
            )
        ) {
            Icon(Icons.Default.UploadFile, contentDescription = null)
            Spacer(modifier = Modifier.width(6.dp))
            Text("انتخاب اکسل ۵ ستونه قیمت (ردیف، کد، نام، واحد، قیمت)", fontWeight = FontWeight.Bold)
        }

        Text("وضعیت: $priceFileLabel (${priceCatalog.size} قلم)", style = MaterialTheme.typography.bodySmall, color = MaterialTheme.colorScheme.primary)

        Box(
            modifier = Modifier
                .weight(1f)
                .fillMaxWidth()
                .border(1.dp, MaterialTheme.colorScheme.primary)
                .background(Color.White)
                .horizontalScroll(hScroll)
        ) {
            LazyColumn {
                item {
                    Row {
                        ExcelCell("ردیف", 60.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("واحد", 75.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("قیمت", 125.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelCell("ویرایش", 70.dp, GridHeaderBg, Color.White, bold = true)
                    }
                }
                itemsIndexed(priceCatalog, key = { _, it -> it.id }) { idx, row ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    val editAction = {
                        editingRow = row
                        priceInput = row.price.toLong().toString()
                    }
                    Row(verticalAlignment = Alignment.CenterVertically) {
                        ExcelCell(row.rowNumber, 60.dp, BlueContainer, OnBlueContainer, bold = true)
                        ExcelCell(row.itemCode, 100.dp, bg, OnBlueContainer)
                        ExcelCell(row.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                        ExcelCell(row.unit, 75.dp, bg, OnBlueContainer)
                        ExcelCell(formatToman(row.price), 125.dp, YellowContainer, OnYellowContainer, bold = true, onClick = editAction)
                        Box(
                            modifier = Modifier
                                .width(70.dp)
                                .height(42.dp)
                                .background(bg)
                                .border(0.7.dp, GridBorderColor),
                            contentAlignment = Alignment.Center
                        ) {
                            IconButton(onClick = editAction, modifier = Modifier.size(32.dp)) {
                                Icon(Icons.Default.Edit, contentDescription = null, tint = BluePrimary)
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page4UnifiedManagerScreen(
    priceFileLabel: String,
    statusMessage: String?,
    totalEstimatedAmount: Double,
    priceCatalog: List<PriceCatalogRow>,
    transformerNames: List<String>,
    lineNames: List<String>,
    transformerItemsMap: Map<String, MutableList<GroupEditableItem>>,
    lineItemsMap: Map<String, MutableList<GroupEditableItem>>,
    allGroupColumns: List<String>,
    exportMatrixRows: List<MatrixExportRow>,
    onTriggerPriceImport: () -> Unit,
    onTriggerTransformer4ColImport: (targetTrans: String, allTrans: Boolean) -> Unit,
    onTriggerLine4ColImport: (targetLine: String) -> Unit,
    onAddLineName: (String) -> Unit,
    onAdjustTransformerQty: (groupName: String, itemId: String, delta: Double) -> Unit,
    onAdjustLineQty: (groupName: String, itemId: String, delta: Double) -> Unit,
    onEditTransformerItem: (groupName: String, itemId: String, qty: Double, price: Double) -> Unit,
    onEditLineItem: (groupName: String, itemId: String, qty: Double, price: Double) -> Unit,
    onRemoveTransformerItem: (groupName: String, itemId: String) -> Unit,
    onRemoveLineItem: (groupName: String, itemId: String) -> Unit,
    onAddTransformerItem: (groupName: String, rowNum: String, code: String, name: String, qty: Double, price: Double) -> Unit,
    onAddLineItem: (groupName: String, rowNum: String, code: String, name: String, qty: Double, price: Double) -> Unit,
    onUpdateCatalogPrice: (id: String, newPrice: Double) -> Unit,
    onExportMatrixExcel: () -> Unit
) {
    var activeSection by remember { mutableIntStateOf(0) } // 0: ترانس‌ها، 1: آرایش خط، 2: اکسل قیمت (۵ ستونه)، 3: ماتریس و خروجی اکسل
    val hScroll = rememberScrollState()

    // کنترل باز بودن هر ترانس یا آرایش خط برای ویرایش اقلام داخلی
    val expandedTransformers = remember { mutableStateMapOf<String, Boolean>() }
    val expandedLines = remember { mutableStateMapOf<String, Boolean>() }

    var newLineArrangementInput by remember { mutableStateOf("") }

    // دیالوگ ویرایش دقیق یک قلم داخلی در ترانس یا آرایش خط
    var editingGroupItem by remember { mutableStateOf<Triple<String, Boolean, GroupEditableItem>?>(null) }
    var editQtyField by remember { mutableStateOf("") }
    var editPriceField by remember { mutableStateOf("") }

    // دیالوگ تغییر قیمت در جدول ۵ ستونه قیمت
    var editingPriceCatalogRow by remember { mutableStateOf<PriceCatalogRow?>(null) }
    var catalogPriceField by remember { mutableStateOf("") }

    if (editingGroupItem != null) {
        val (gName, isLine, targetItem) = editingGroupItem!!
        AlertDialog(
            onDismissRequest = { editingGroupItem = null },
            title = { Text("ویرایش قلم: ${targetItem.itemName}", fontWeight = FontWeight.Bold) },
            text = {
                Column(verticalArrangement = Arrangement.spacedBy(8.dp)) {
                    OutlinedTextField(
                        value = editQtyField,
                        onValueChange = { editQtyField = it },
                        label = { Text("تعداد در $gName") },
                        keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                        singleLine = true
                    )
                    OutlinedTextField(
                        value = editPriceField,
                        onValueChange = { editPriceField = it },
                        label = { Text("قیمت واحد (تومان)") },
                        keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                        singleLine = true
                    )
                }
            },
            confirmButton = {
                Button(onClick = {
                    val q = parseCleanDouble(editQtyField, targetItem.qty)
                    val p = parseCleanPrice(editPriceField)
                    if (isLine) {
                        onEditLineItem(gName, targetItem.id, q, p)
                    } else {
                        onEditTransformerItem(gName, targetItem.id, q, p)
                    }
                    editingGroupItem = null
                }) { Text("ذخیره تغییرات") }
            },
            dismissButton = {
                TextButton(onClick = { editingGroupItem = null }) { Text("انصراف") }
            }
        )
    }

    if (editingPriceCatalogRow != null) {
        val rowObj = editingPriceCatalogRow!!
        AlertDialog(
            onDismissRequest = { editingPriceCatalogRow = null },
            title = { Text("تغییر قیمت: ${rowObj.itemName}", fontWeight = FontWeight.Bold) },
            text = {
                OutlinedTextField(
                    value = catalogPriceField,
                    onValueChange = { catalogPriceField = it },
                    label = { Text("قیمت جدید (تومان)") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                    singleLine = true
                )
            },
            confirmButton = {
                Button(onClick = {
                    onUpdateCatalogPrice(rowObj.id, parseCleanPrice(catalogPriceField))
                    editingPriceCatalogRow = null
                }) { Text("ثبت قیمت") }
            },
            dismissButton = {
                TextButton(onClick = { editingPriceCatalogRow = null }) { Text("انصراف") }
            }
        )
    }

    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        // نوار بالای صفحه ۴: جمع کل + دکمه استخراج اکسل نهایی
        item {
            Card(
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
                modifier = Modifier.fillMaxWidth()
            ) {
                Row(
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(10.dp),
                    horizontalArrangement = Arrangement.SpaceBetween,
                    verticalAlignment = Alignment.CenterVertically
                ) {
                    Text(
                        text = "جمع کل: ${formatToman(totalEstimatedAmount)} تومان",
                        fontWeight = FontWeight.Bold,
                        color = MaterialTheme.colorScheme.onSecondary,
                        style = MaterialTheme.typography.bodyMedium
                    )
                    Button(
                        onClick = onExportMatrixExcel,
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.primary,
                            contentColor = MaterialTheme.colorScheme.onPrimary
                        )
                    ) {
                        Icon(Icons.Default.Download, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(6.dp))
                        Text("خروجی اکسل کل", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }

        if (statusMessage != null) {
            item {
                Text(
                    text = statusMessage,
                    style = MaterialTheme.typography.bodySmall,
                    color = OnYellowContainer,
                    modifier = Modifier
                        .fillMaxWidth()
                        .background(YellowContainer)
                        .border(1.dp, YellowAccent)
                        .padding(8.dp)
                )
            }
        }

        // تب‌های بخش‌های صفحه ۴
        item {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .horizontalScroll(rememberScrollState()),
                horizontalArrangement = Arrangement.spacedBy(6.dp)
            ) {
                val sectionLabels = listOf(
                    "ترانس‌ها (۴ ستونه)",
                    "آرایش خط (۴ ستونه)",
                    "اکسل قیمت (۵ ستونه)",
                    "ماتریس و خروجی اکسل"
                )
                sectionLabels.forEachIndexed { idx, lbl ->
                    FilterChip(
                        selected = activeSection == idx,
                        onClick = { activeSection = idx },
                        label = { Text(lbl, fontWeight = FontWeight.Bold) },
                        colors = FilterChipDefaults.filterChipColors(
                            selectedContainerColor = MaterialTheme.colorScheme.secondary,
                            selectedLabelColor = MaterialTheme.colorScheme.onSecondary,
                            containerColor = MaterialTheme.colorScheme.primaryContainer,
                            labelColor = MaterialTheme.colorScheme.onPrimaryContainer
                        )
                    )
                }
            }
        }

        // بخش ۰: وارد کردن اکسل ۴ ستونه و لیست ترانس‌ها در همان صفحه ۴ با قابلیت باز کردن و ویرایش اقلام داخلی
        if (activeSection == 0) {
            item {
                Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                    Button(
                        onClick = { onTriggerTransformer4ColImport(transformerNames.first(), true) },
                        modifier = Modifier.weight(1f),
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.primary,
                            contentColor = MaterialTheme.colorScheme.onPrimary
                        )
                    ) {
                        Icon(Icons.Default.UploadFile, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(4.dp))
                        Text("اکسل ۴ ستونه همه ترانس‌ها", maxLines = 1, overflow = TextOverflow.Ellipsis)
                    }
                    OutlinedButton(
                        onClick = onTriggerPriceImport,
                        modifier = Modifier.weight(1f),
                        colors = ButtonDefaults.outlinedButtonColors(
                            containerColor = YellowContainer,
                            contentColor = OnYellowContainer
                        )
                    ) {
                        Text("اکسل ۵ ستونه قیمت", maxLines = 1, overflow = TextOverflow.Ellipsis)
                    }
                }
            }

            itemsIndexed(transformerNames) { _, tName ->
                val isOpen = expandedTransformers[tName] ?: false
                val itemsList = transformerItemsMap.getOrPut(tName) { mutableStateListOf() }

                EditableGroupAccordionCard(
                    groupTitle = tName,
                    badgeText = "${itemsList.size} قلم",
                    isExpanded = isOpen,
                    isLineArrangement = false,
                    items = itemsList,
                    onToggleExpand = { expandedTransformers[tName] = !isOpen },
                    onImport4ColForThisGroup = { onTriggerTransformer4ColImport(tName, false) },
                    onAdjustQty = { itemId, delta -> onAdjustTransformerQty(tName, itemId, delta) },
                    onOpenEditDialog = { item ->
                        editingGroupItem = Triple(tName, false, item)
                        editQtyField = formatQty(item.qty)
                        editPriceField = item.unitPrice.toLong().toString()
                    },
                    onRemoveItem = { itemId -> onRemoveTransformerItem(tName, itemId) },
                    onAddItem = { rNum, code, name, qty, price ->
                        onAddTransformerItem(tName, rNum, code, name, qty, price)
                    }
                )
            }
        }

        // بخش ۱: افزودن آرایش خط، وارد کردن اکسل ۴ ستونه آرایش خط و لیست آرایش‌ها در همان صفحه ۴ با قابلیت باز کردن و ویرایش اقلام داخلی
        if (activeSection == 1) {
            item {
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                    border = BorderStroke(1.dp, MaterialTheme.colorScheme.primary)
                ) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(10.dp),
                        horizontalArrangement = Arrangement.spacedBy(8.dp),
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        OutlinedTextField(
                            value = newLineArrangementInput,
                            onValueChange = { newLineArrangementInput = it },
                            label = { Text("نام آرایش خط جدید (مثلاً 3F-2)") },
                            singleLine = true,
                            modifier = Modifier.weight(1f)
                        )
                        Button(
                            onClick = {
                                if (newLineArrangementInput.isNotBlank()) {
                                    onAddLineName(newLineArrangementInput)
                                    newLineArrangementInput = ""
                                }
                            },
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.secondary,
                                contentColor = MaterialTheme.colorScheme.onSecondary
                            )
                        ) {
                            Icon(Icons.Default.Add, contentDescription = null, modifier = Modifier.size(18.dp))
                            Spacer(modifier = Modifier.width(4.dp))
                            Text("افزودن آرایش")
                        }
                    }
                }
            }

            itemsIndexed(lineNames) { _, lName ->
                val isOpen = expandedLines[lName] ?: false
                val itemsList = lineItemsMap.getOrPut(lName) { mutableStateListOf() }

                EditableGroupAccordionCard(
                    groupTitle = "آرایش خط: $lName",
                    badgeText = "${itemsList.size} قلم",
                    isExpanded = isOpen,
                    isLineArrangement = true,
                    items = itemsList,
                    onToggleExpand = { expandedLines[lName] = !isOpen },
                    onImport4ColForThisGroup = { onTriggerLine4ColImport(lName) },
                    onAdjustQty = { itemId, delta -> onAdjustLineQty(lName, itemId, delta) },
                    onOpenEditDialog = { item ->
                        editingGroupItem = Triple(lName, true, item)
                        editQtyField = formatQty(item.qty)
                        editPriceField = item.unitPrice.toLong().toString()
                    },
                    onRemoveItem = { itemId -> onRemoveLineItem(lName, itemId) },
                    onAddItem = { rNum, code, name, qty, price ->
                        onAddLineItem(lName, rNum, code, name, qty, price)
                    }
                )
            }
        }

        // بخش ۲: جدول اکسلی ۵ ستونه قیمت‌ها با امکان تغییر قیمت اقلام
        if (activeSection == 2) {
            item {
                Button(
                    onClick = onTriggerPriceImport,
                    modifier = Modifier.fillMaxWidth(),
                    colors = ButtonDefaults.buttonColors(
                        containerColor = MaterialTheme.colorScheme.secondary,
                        contentColor = MaterialTheme.colorScheme.onSecondary
                    )
                ) {
                    Icon(Icons.Default.UploadFile, contentDescription = null)
                    Spacer(modifier = Modifier.width(6.dp))
                    Text("وارد کردن اکسل ۵ ستونه قیمت (ردیف، کد، نام، واحد، قیمت)", fontWeight = FontWeight.Bold)
                }
                Spacer(modifier = Modifier.height(4.dp))
                Text(
                    text = "فایل فعلی: $priceFileLabel — برای تغییر قیمت هر ردیف روی آن بزنید.",
                    style = MaterialTheme.typography.bodySmall,
                    color = MaterialTheme.colorScheme.primary
                )
                Spacer(modifier = Modifier.height(6.dp))

                Box(
                    modifier = Modifier
                        .fillMaxWidth()
                        .height(360.dp)
                        .border(1.dp, MaterialTheme.colorScheme.primary)
                        .background(Color.White)
                        .horizontalScroll(hScroll)
                ) {
                    LazyColumn {
                        item {
                            Row {
                                ExcelCell("ردیف", 60.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("واحد", 75.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("قیمت", 125.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("تغییر قیمت", 80.dp, GridHeaderBg, Color.White, bold = true)
                            }
                        }
                        itemsIndexed(priceCatalog, key = { _, it -> it.id }) { idx, row ->
                            val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                            val openEditPrice = {
                                editingPriceCatalogRow = row
                                catalogPriceField = row.price.toLong().toString()
                            }
                            Row(verticalAlignment = Alignment.CenterVertically) {
                                ExcelCell(row.rowNumber, 60.dp, BlueContainer, OnBlueContainer, bold = true)
                                ExcelCell(row.itemCode, 100.dp, bg, OnBlueContainer)
                                ExcelCell(row.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                                ExcelCell(row.unit, 75.dp, bg, OnBlueContainer)
                                ExcelCell(formatToman(row.price), 125.dp, YellowContainer, OnYellowContainer, bold = true, onClick = openEditPrice)
                                Box(
                                    modifier = Modifier
                                        .width(80.dp)
                                        .height(42.dp)
                                        .background(bg)
                                        .border(0.7.dp, GridBorderColor),
                                    contentAlignment = Alignment.Center
                                ) {
                                    IconButton(onClick = openEditPrice, modifier = Modifier.size(32.dp)) {
                                        Icon(Icons.Default.Edit, contentDescription = null, tint = BluePrimary)
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        // بخش ۳: پیش‌نمایش اکسلی ماتریس نهایی و استخراج فایل اکسل کل
        if (activeSection == 3) {
            item {
                Button(
                    onClick = onExportMatrixExcel,
                    modifier = Modifier.fillMaxWidth(),
                    colors = ButtonDefaults.buttonColors(
                        containerColor = MaterialTheme.colorScheme.secondary,
                        contentColor = MaterialTheme.colorScheme.onSecondary
                    )
                ) {
                    Icon(Icons.Default.Download, contentDescription = null)
                    Spacer(modifier = Modifier.width(6.dp))
                    Text("استخراج خروجی اکسل (۳ ستون اول + ستون‌های ترانس و آرایش)", fontWeight = FontWeight.Bold)
                }
                Spacer(modifier = Modifier.height(6.dp))

                Box(
                    modifier = Modifier
                        .fillMaxWidth()
                        .height(360.dp)
                        .border(1.dp, MaterialTheme.colorScheme.primary)
                        .background(Color.White)
                        .horizontalScroll(hScroll)
                ) {
                    LazyColumn {
                        item {
                            Row {
                                ExcelCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                                allGroupColumns.forEach { gCol ->
                                    ExcelCell(gCol, 95.dp, GridHeaderBg, Color.White, bold = true)
                                }
                            }
                        }
                        itemsIndexed(exportMatrixRows) { idx, mRow ->
                            val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                            Row {
                                ExcelCell(mRow.rowNumber, 55.dp, BlueContainer, OnBlueContainer, bold = true)
                                ExcelCell(mRow.itemCode, 100.dp, bg, OnBlueContainer)
                                ExcelCell(mRow.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                                allGroupColumns.forEach { gCol ->
                                    val q = mRow.qtyByGroup[gCol] ?: 0.0
                                    ExcelCell(
                                        text = formatQty(q),
                                        width = 95.dp,
                                        bgColor = if (q > 0.0) YellowContainer else bg,
                                        textColor = OnBlueContainer,
                                        bold = q > 0.0
                                    )
                                }
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun EditableGroupAccordionCard(
    groupTitle: String,
    badgeText: String,
    isExpanded: Boolean,
    isLineArrangement: Boolean,
    items: List<GroupEditableItem>,
    onToggleExpand: () -> Unit,
    onImport4ColForThisGroup: () -> Unit,
    onAdjustQty: (itemId: String, delta: Double) -> Unit,
    onOpenEditDialog: (GroupEditableItem) -> Unit,
    onRemoveItem: (itemId: String) -> Unit,
    onAddItem: (rowNum: String, code: String, name: String, qty: Double, price: Double) -> Unit
) {
    val tableHScroll = rememberScrollState()
    var newRowNum by remember { mutableStateOf("") }
    var newCode by remember { mutableStateOf("") }
    var newName by remember { mutableStateOf("") }
    var newQty by remember { mutableStateOf("1") }
    var newPrice by remember { mutableStateOf("0") }

    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
        border = BorderStroke(
            width = if (isExpanded) 2.dp else 1.dp,
            color = if (isExpanded) MaterialTheme.colorScheme.secondary else MaterialTheme.colorScheme.primary.copy(alpha = 0.4f)
        )
    ) {
        Column(modifier = Modifier.fillMaxWidth()) {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .clickable(onClick = onToggleExpand)
                    .padding(12.dp),
                horizontalArrangement = Arrangement.SpaceBetween,
                verticalAlignment = Alignment.CenterVertically
            ) {
                Text(
                    text = "$groupTitle ($badgeText)",
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.primary,
                    modifier = Modifier.weight(1f)
                )
                Icon(
                    imageVector = if (isExpanded) Icons.Default.ExpandLess else Icons.Default.ExpandMore,
                    contentDescription = null,
                    tint = MaterialTheme.colorScheme.primary
                )
            }

            AnimatedVisibility(visible = isExpanded) {
                Column(
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(start = 10.dp, end = 10.dp, bottom = 12.dp),
                    verticalArrangement = Arrangement.spacedBy(8.dp)
                ) {
                    OutlinedButton(
                        onClick = onImport4ColForThisGroup,
                        modifier = Modifier.fillMaxWidth(),
                        colors = ButtonDefaults.outlinedButtonColors(
                            containerColor = YellowContainer,
                            contentColor = OnYellowContainer
                        )
                    ) {
                        Icon(Icons.Default.UploadFile, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(6.dp))
                        Text(
                            if (isLineArrangement) "وارد کردن اکسل ۴ ستونه برای این آرایش" else "وارد کردن اکسل ۴ ستونه برای این ترانس",
                            fontWeight = FontWeight.Bold
                        )
                    }

                    // جدول اکسلی اقلام داخلی قابل ویرایش
                    Box(
                        modifier = Modifier
                            .fillMaxWidth()
                            .border(1.dp, MaterialTheme.colorScheme.primary)
                            .background(Color.White)
                            .horizontalScroll(tableHScroll)
                    ) {
                        Column {
                            Row {
                                ExcelCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("کد کالا", 95.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("نام کالا", 170.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("تعداد (- / +)", 135.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("قیمت", 105.dp, GridHeaderBg, Color.White, bold = true)
                                ExcelCell("ویرایش/حذف", 90.dp, GridHeaderBg, Color.White, bold = true)
                            }

                            items.forEachIndexed { idx, item ->
                                val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                                Row(verticalAlignment = Alignment.CenterVertically) {
                                    ExcelCell(item.rowNumber, 55.dp, BlueContainer, OnBlueContainer, bold = true)
                                    ExcelCell(item.itemCode, 95.dp, bg, OnBlueContainer)
                                    ExcelCell(item.itemName, 170.dp, bg, OnBlueContainer, bold = true)

                                    Row(
                                        modifier = Modifier
                                            .width(135.dp)
                                            .height(42.dp)
                                            .background(YellowContainer)
                                            .border(0.7.dp, GridBorderColor)
                                            .padding(horizontal = 4.dp),
                                        horizontalArrangement = Arrangement.SpaceBetween,
                                        verticalAlignment = Alignment.CenterVertically
                                    ) {
                                        IconButton(onClick = { onAdjustQty(item.id, -1.0) }, modifier = Modifier.size(28.dp)) {
                                            Icon(Icons.Default.Remove, contentDescription = null, tint = BluePrimary, modifier = Modifier.size(16.dp))
                                        }
                                        Text(formatQty(item.qty), fontWeight = FontWeight.Bold, color = OnYellowContainer, style = MaterialTheme.typography.bodySmall)
                                        IconButton(onClick = { onAdjustQty(item.id, 1.0) }, modifier = Modifier.size(28.dp)) {
                                            Icon(Icons.Default.Add, contentDescription = null, tint = BluePrimary, modifier = Modifier.size(16.dp))
                                        }
                                    }

                                    ExcelCell(formatToman(item.unitPrice), 105.dp, bg, OnBlueContainer)

                                    Row(
                                        modifier = Modifier
                                            .width(90.dp)
                                            .height(42.dp)
                                            .background(bg)
                                            .border(0.7.dp, GridBorderColor),
                                        horizontalArrangement = Arrangement.Center,
                                        verticalAlignment = Alignment.CenterVertically
                                    ) {
                                        IconButton(onClick = { onOpenEditDialog(item) }, modifier = Modifier.size(30.dp)) {
                                            Icon(Icons.Default.Edit, contentDescription = null, tint = BluePrimary, modifier = Modifier.size(17.dp))
                                        }
                                        IconButton(onClick = { onRemoveItem(item.id) }, modifier = Modifier.size(30.dp)) {
                                            Icon(Icons.Default.Delete, contentDescription = null, tint = BluePrimary, modifier = Modifier.size(17.dp))
                                        }
                                    }
                                }
                            }
                        }
                    }

                    // افزودن قلم جدید به همین ترانس یا آرایش خط
                    Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(6.dp)) {
                        OutlinedTextField(
                            value = newRowNum,
                            onValueChange = { newRowNum = it },
                            label = { Text("ردیف") },
                            singleLine = true,
                            modifier = Modifier.weight(0.6f)
                        )
                        OutlinedTextField(
                            value = newCode,
                            onValueChange = { newCode = it },
                            label = { Text("کد") },
                            singleLine = true,
                            modifier = Modifier.weight(0.9f)
                        )
                        OutlinedTextField(
                            value = newName,
                            onValueChange = { newName = it },
                            label = { Text("نام کالا") },
                            singleLine = true,
                            modifier = Modifier.weight(1.5f)
                        )
                    }

                    Row(
                        modifier = Modifier.fillMaxWidth(),
                        horizontalArrangement = Arrangement.spacedBy(6.dp),
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        OutlinedTextField(
                            value = newQty,
                            onValueChange = { newQty = it },
                            label = { Text("تعداد") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                            singleLine = true,
                            modifier = Modifier.weight(0.8f)
                        )
                        OutlinedTextField(
                            value = newPrice,
                            onValueChange = { newPrice = it },
                            label = { Text("قیمت") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                            singleLine = true,
                            modifier = Modifier.weight(1f)
                        )
                        Button(
                            onClick = {
                                if (newName.isNotBlank()) {
                                    onAddItem(
                                        newRowNum,
                                        newCode,
                                        newName,
                                        parseCleanDouble(newQty, 1.0),
                                        parseCleanPrice(newPrice)
                                    )
                                    newRowNum = ""
                                    newCode = ""
                                    newName = ""
                                    newQty = "1"
                                }
                            },
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.primary,
                                contentColor = MaterialTheme.colorScheme.onPrimary
                            )
                        ) {
                            Text("ثبت قلم", fontWeight = FontWeight.Bold)
                        }
                    }
                }
            }
        }
    }
}
