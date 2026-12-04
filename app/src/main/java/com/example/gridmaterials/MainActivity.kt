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
import androidx.compose.material.icons.filled.CheckCircle
import androidx.compose.material.icons.filled.Delete
import androidx.compose.material.icons.filled.Download
import androidx.compose.material.icons.filled.Edit
import androidx.compose.material.icons.filled.ExpandLess
import androidx.compose.material.icons.filled.ExpandMore
import androidx.compose.material.icons.filled.FolderSpecial
import androidx.compose.material.icons.filled.Remove
import androidx.compose.material.icons.filled.UploadFile
import androidx.compose.material3.AlertDialog
import androidx.compose.material3.Button
import androidx.compose.material3.ButtonDefaults
import androidx.compose.material3.Card
import androidx.compose.material3.CardDefaults
import androidx.compose.material3.DropdownMenu
import androidx.compose.material3.DropdownMenuItem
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

// سطر اکسل ۵ ستونه قیمت: [0] ردیف، [1] کد کالا، [2] نام کالا، [3] واحد، [4] قیمت
data class PriceRow(
    val id: String = UUID.randomUUID().toString(),
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val unit: String,
    val price: Double
)

// قلم ۴ ستونه ترانس یا آرایش خط (بدون نیاز به قیمت در این بخش)
data class FourColItem(
    val id: String = UUID.randomUUID().toString(),
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val qty: Double
)

// قلم لیست اضافی در صفحه ۴ (کد کالا همیشه "1")
data class ExtraCatalogItem(
    val id: String = UUID.randomUUID().toString(),
    val itemCode: String = "1",
    val itemName: String,
    val price: Double,
    val unit: String = "عدد"
)

data class ProjectLineSelection(
    val lineName: String,
    val count: Double
)

data class ProjectExtraSelection(
    val item: ExtraCatalogItem,
    val qty: Double
)

data class ProjectRecord(
    val id: String = UUID.randomUUID().toString(),
    val projectName: String,
    val transformerName: String,
    val transformerCount: Double,
    val lines: List<ProjectLineSelection>,
    val extraItems: List<ProjectExtraSelection>
)

data class ResolvedProjectRow(
    val source: String,
    val itemCode: String,
    val itemName: String,
    val qty: Double,
    val unitPrice: Double
) {
    val totalPrice: Double get() = qty * unitPrice
}

data class MatrixRow(
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val qtyByGroup: Map<String, Double>
)

private enum class ExcelImportKind {
    NONE,
    PRICE_5COL,
    TRANSFORMER_4COL,
    LINE_4COL
}

private object DefaultGroups {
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

private fun parseNum(raw: String, fallback: Double): Double {
    val clean = raw.trim().replace("٬", "").replace(",", ".")
    return clean.toDoubleOrNull() ?: fallback
}

private fun parsePrice(raw: String): Double {
    val clean = raw.trim().replace("٬", "").replace(",", "")
    return clean.toDoubleOrNull() ?: 0.0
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

// اکسل ۵ ستونه قیمت: [0] ردیف، [1] کد کالا، [2] نام کالا، [3] واحد، [4] قیمت
private fun readFiveColPriceExcel(context: Context, uri: Uri): Result<List<PriceRow>> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("امکان باز کردن فایل اکسل قیمت وجود ندارد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val sheet = wb.getSheetAt(0)
                val formatter = DataFormatter()
                val list = mutableListOf<PriceRow>()

                for (r in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(r) ?: continue
                    val rowNum = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val name = formatter.formatCellValue(row.getCell(2)).trim()
                    val unit = formatter.formatCellValue(row.getCell(3)).trim().ifEmpty { "عدد" }
                    val price = parsePrice(formatter.formatCellValue(row.getCell(4)))

                    if (rowNum.isEmpty() && code.isEmpty() && name.isEmpty()) continue

                    list.add(
                        PriceRow(
                            rowNumber = rowNum.ifEmpty { r.toString() },
                            itemCode = code.ifEmpty { "-" },
                            itemName = name.ifEmpty { code.ifEmpty { "قلم ${list.size + 1}" } },
                            unit = unit,
                            price = price
                        )
                    )
                }
                list
            }
        }
    }
}

// اکسل ۴ ستونه ترانس یا آرایش خط: [0] ردیف، [1] کد کالا، [2] نام کالا، [3] تعداد (بدون نیاز به قیمت)
private fun readFourColGroupExcel(context: Context, uri: Uri): Result<List<FourColItem>> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("امکان باز کردن فایل اکسل ۴ ستونه وجود ندارد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val sheet = wb.getSheetAt(0)
                val formatter = DataFormatter()
                val list = mutableListOf<FourColItem>()

                for (r in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(r) ?: continue
                    val rowNum = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val name = formatter.formatCellValue(row.getCell(2)).trim()
                    val qty = parseNum(formatter.formatCellValue(row.getCell(3)), 1.0)

                    if (rowNum.isEmpty() && code.isEmpty() && name.isEmpty()) continue

                    list.add(
                        FourColItem(
                            rowNumber = rowNum.ifEmpty { r.toString() },
                            itemCode = code.ifEmpty { "-" },
                            itemName = name.ifEmpty { code.ifEmpty { "قلم ${list.size + 1}" } },
                            qty = qty.coerceAtLeast(0.0)
                        )
                    )
                }
                list
            }
        }
    }
}

private fun resolveProjectRows(
    project: ProjectRecord,
    transformerItems: Map<String, List<FourColItem>>,
    lineItems: Map<String, List<FourColItem>>,
    priceByName: Map<String, Double>,
    priceByCode: Map<String, Double>
): List<ResolvedProjectRow> {
    fun lookupPrice(code: String, name: String): Double {
        return priceByName[name.trim().lowercase(Locale.ROOT)]
            ?: priceByCode[code.trim().lowercase(Locale.ROOT)]
            ?: 0.0
    }

    val rows = mutableListOf<ResolvedProjectRow>()

    // ۱) اقلام ترانس انتخاب‌شده در تعداد ترانس
    val tItems = transformerItems[project.transformerName].orEmpty()
    if (tItems.isNotEmpty()) {
        tItems.forEach { item ->
            val q = item.qty * project.transformerCount
            rows.add(
                ResolvedProjectRow(
                    source = "ترانس (${project.transformerName} × ${formatQty(project.transformerCount)})",
                    itemCode = item.itemCode,
                    itemName = item.itemName,
                    qty = q,
                    unitPrice = lookupPrice(item.itemCode, item.itemName)
                )
            )
        }
    } else {
        rows.add(
            ResolvedProjectRow(
                source = "ترانس",
                itemCode = "-",
                itemName = project.transformerName,
                qty = project.transformerCount,
                unitPrice = lookupPrice("-", project.transformerName)
            )
        )
    }

    // ۲) اقلام آرایش‌های خط در تعداد هر آرایش
    project.lines.forEach { lSel ->
        val lItems = lineItems[lSel.lineName].orEmpty()
        if (lItems.isNotEmpty()) {
            lItems.forEach { item ->
                val q = item.qty * lSel.count
                rows.add(
                    ResolvedProjectRow(
                        source = "آرایش خط (${lSel.lineName} × ${formatQty(lSel.count)})",
                        itemCode = item.itemCode,
                        itemName = item.itemName,
                        qty = q,
                        unitPrice = lookupPrice(item.itemCode, item.itemName)
                    )
                )
            }
        } else {
            rows.add(
                ResolvedProjectRow(
                    source = "آرایش خط",
                    itemCode = "-",
                    itemName = "آرایش خط ${lSel.lineName}",
                    qty = lSel.count,
                    unitPrice = lookupPrice("-", lSel.lineName)
                )
            )
        }
    }

    // ۳) سایر اقلام / اقلام اضافی (کد کالا = 1)
    project.extraItems.forEach { ex ->
        val effectivePrice = if (ex.item.price > 0.0) {
            ex.item.price
        } else {
            lookupPrice(ex.item.itemCode, ex.item.itemName)
        }
        rows.add(
            ResolvedProjectRow(
                source = "سایر اقلام / اضافی",
                itemCode = ex.item.itemCode.ifBlank { "1" },
                itemName = ex.item.itemName,
                qty = ex.qty,
                unitPrice = effectivePrice
            )
        )
    }

    return rows
}

private fun buildExportMatrix(
    columns: List<String>,
    transformerMap: Map<String, List<FourColItem>>,
    lineMap: Map<String, List<FourColItem>>
): List<MatrixRow> {
    val allMap: Map<String, List<FourColItem>> = buildMap {
        putAll(transformerMap)
        putAll(lineMap)
    }

    val keyList = mutableListOf<String>()
    val seen = linkedSetOf<String>()

    columns.forEach { col ->
        allMap[col].orEmpty().forEach { item ->
            val k = "${item.itemCode.trim()}||${item.itemName.trim()}"
            if (seen.add(k)) keyList.add(k)
        }
    }

    return keyList.mapIndexed { idx, key ->
        val split = key.split("||", limit = 2)
        val code = split.getOrElse(0) { "-" }
        val name = split.getOrElse(1) { "-" }
        val qtyMap = linkedMapOf<String, Double>()
        columns.forEach { col ->
            val sum = allMap[col].orEmpty()
                .filter { it.itemCode.trim() == code && it.itemName.trim() == name }
                .sumOf { it.qty }
            qtyMap[col] = sum
        }
        MatrixRow(
            rowNumber = (idx + 1).toString(),
            itemCode = code,
            itemName = name,
            qtyByGroup = qtyMap
        )
    }
}

private fun writeMatrixXlsx(
    context: Context,
    uri: Uri,
    groupColumns: List<String>,
    rows: List<MatrixRow>
): Result<Unit> {
    return runCatching {
        val stream = context.contentResolver.openOutputStream(uri)
            ?: error("امکان نوشتن فایل خروجی وجود ندارد.")

        stream.use { out ->
            XSSFWorkbook().use { wb ->
                val sheet = wb.createSheet("خروجی ترانس و آرایش")
                val header = sheet.createRow(0)
                header.createCell(0).setCellValue("ردیف")
                header.createCell(1).setCellValue("کد کالا")
                header.createCell(2).setCellValue("نام کالا")
                groupColumns.forEachIndexed { i, col ->
                    header.createCell(3 + i).setCellValue(col)
                }

                rows.forEachIndexed { rIdx, mRow ->
                    val r = sheet.createRow(rIdx + 1)
                    r.createCell(0).setCellValue((rIdx + 1).toDouble())
                    r.createCell(1).setCellValue(mRow.itemCode)
                    r.createCell(2).setCellValue(mRow.itemName)
                    groupColumns.forEachIndexed { cIdx, col ->
                        r.createCell(3 + cIdx).setCellValue(mRow.qtyByGroup[col] ?: 0.0)
                    }
                }

                wb.write(out)
            }
        }
    }
}

class MainActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent {
            CompositionLocalProvider(LocalLayoutDirection provides LayoutDirection.Rtl) {
                MaterialTheme(colorScheme = BlueYellowColorScheme) {
                    GridMaterialsApp()
                }
            }
        }
    }
}

@OptIn(ExperimentalMaterial3Api::class)
@Composable
fun GridMaterialsApp() {
    val context = LocalContext.current

    var currentPage by remember { mutableIntStateOf(0) }

    // اکسل ۵ ستونه قیمت (فقط برای محاسبه مبلغ کل استفاده می‌شود)
    val priceRows = remember { mutableStateListOf<PriceRow>() }
    var priceFileLabel by remember { mutableStateOf("اکسل ۵ ستونه قیمت انتخاب نشده است") }
    var bannerText by remember { mutableStateOf<String?>(null) }

    // نام ترانس‌ها و آرایش‌های خط
    val transformerNames = remember { mutableStateListOf<String>().apply { addAll(DefaultGroups.transformers) } }
    val lineNames = remember { mutableStateListOf<String>().apply { addAll(DefaultGroups.lineArrangements) } }

    // اقلام ۴ ستونه ترانس و آرایش خط (بدون نیاز به قیمت)
    val transformerItemsMap = remember { mutableStateMapOf<String, MutableList<FourColItem>>() }
    val lineItemsMap = remember { mutableStateMapOf<String, MutableList<FourColItem>>() }

    // لیست اضافی در صفحه ۴ (کد کالا همیشه "1")
    val extraCatalog = remember { mutableStateListOf<ExtraCatalogItem>() }

    // پروژه‌های ثبت‌شده در صفحه ۱ و قابل کلیک در صفحه ۲
    val projects = remember { mutableStateListOf<ProjectRecord>() }
    var selectedProjectIdForPage2 by remember { mutableStateOf<String?>(null) }

    var importKind by remember { mutableStateOf(ExcelImportKind.NONE) }
    var importTargetGroup by remember { mutableStateOf(DefaultGroups.transformers.first()) }
    var importAllTransformers by remember { mutableStateOf(false) }

    val priceByName: Map<String, Double> = remember(priceRows.size, priceRows.toList()) {
        buildMap {
            priceRows.forEach { r ->
                put(r.itemName.trim().lowercase(Locale.ROOT), r.price)
            }
        }
    }

    val priceByCode: Map<String, Double> = remember(priceRows.size, priceRows.toList()) {
        buildMap {
            priceRows.forEach { r ->
                if (r.itemCode.isNotBlank() && r.itemCode != "-") {
                    put(r.itemCode.trim().lowercase(Locale.ROOT), r.price)
                }
            }
        }
    }

    val allGroupColumns: List<String> = remember(transformerNames.toList(), lineNames.toList()) {
        transformerNames + lineNames
    }

    val matrixRows: List<MatrixRow> = remember(
        allGroupColumns,
        transformerItemsMap.entries.map { it.key to it.value.toList() },
        lineItemsMap.entries.map { it.key to it.value.toList() }
    ) {
        buildExportMatrix(
            columns = allGroupColumns,
            transformerMap = transformerItemsMap.mapValues { it.value.toList() },
            lineMap = lineItemsMap.mapValues { it.value.toList() }
        )
    }

    val excelPicker = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.GetContent()
    ) { uri: Uri? ->
        if (uri != null) {
            when (importKind) {
                ExcelImportKind.PRICE_5COL -> {
                    readFiveColPriceExcel(context, uri)
                        .onSuccess { rows ->
                            priceRows.clear()
                            priceRows.addAll(rows)
                            priceFileLabel = uri.lastPathSegment ?: "prices.xlsx"
                            bannerText = "اکسل ۵ ستونه قیمت با ${rows.size} قلم بارگذاری شد."
                        }
                        .onFailure { e ->
                            bannerText = "خطا در اکسل قیمت: ${e.message}"
                        }
                }

                ExcelImportKind.TRANSFORMER_4COL -> {
                    readFourColGroupExcel(context, uri)
                        .onSuccess { rows ->
                            if (importAllTransformers) {
                                transformerNames.forEach { t ->
                                    transformerItemsMap[t] = mutableStateListOf<FourColItem>().apply {
                                        addAll(rows.map { it.copy(id = UUID.randomUUID().toString()) })
                                    }
                                }
                                bannerText = "اکسل ۴ ستونه (${rows.size} قلم) برای همه ترانس‌ها ثبت شد."
                            } else {
                                transformerItemsMap[importTargetGroup] =
                                    mutableStateListOf<FourColItem>().apply { addAll(rows) }
                                bannerText = "اکسل ۴ ستونه (${rows.size} قلم) برای «$importTargetGroup» ثبت شد."
                            }
                        }
                        .onFailure { e ->
                            bannerText = "خطا در اکسل ۴ ستونه ترانس: ${e.message}"
                        }
                }

                ExcelImportKind.LINE_4COL -> {
                    readFourColGroupExcel(context, uri)
                        .onSuccess { rows ->
                            lineItemsMap[importTargetGroup] =
                                mutableStateListOf<FourColItem>().apply { addAll(rows) }
                            bannerText = "اکسل ۴ ستونه (${rows.size} قلم) برای آرایش خط «$importTargetGroup» ثبت شد."
                        }
                        .onFailure { e ->
                            bannerText = "خطا در اکسل ۴ ستونه آرایش خط: ${e.message}"
                        }
                }

                ExcelImportKind.NONE -> Unit
            }
        }
        importKind = ExcelImportKind.NONE
    }

    val matrixSaver = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.CreateDocument("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    ) { outUri: Uri? ->
        if (outUri != null) {
            writeMatrixXlsx(context, outUri, allGroupColumns, matrixRows)
                .onSuccess {
                    bannerText = "فایل خروجی اکسل با ${matrixRows.size} ردیف و ${allGroupColumns.size} ستون گروه ذخیره شد."
                }
                .onFailure { e ->
                    bannerText = "خطا در ذخیره فایل اکسل: ${e.message}"
                }
        }
    }

    fun updateCatalogPrice(rowId: String, newPrice: Double) {
        val safePrice = newPrice.coerceAtLeast(0.0)
        val idx = priceRows.indexOfFirst { it.id == rowId }
        if (idx >= 0) {
            priceRows[idx] = priceRows[idx].copy(price = safePrice)
            bannerText = "قیمت «${priceRows[idx].itemName}» به ${formatToman(safePrice)} تومان تغییر کرد."
        }
    }

    fun addFourColItem(
        targetMap: MutableMap<String, MutableList<FourColItem>>,
        groupName: String,
        codeInput: String,
        nameInput: String,
        qty: Double
    ) {
        val cleanName = nameInput.trim().ifEmpty { codeInput.trim() }
        if (cleanName.isEmpty()) return
        val list = targetMap.getOrPut(groupName) { mutableStateListOf<FourColItem>() }
        list.add(
            FourColItem(
                rowNumber = (list.size + 1).toString(),
                itemCode = codeInput.trim().ifEmpty { "-" },
                itemName = cleanName,
                qty = qty.coerceAtLeast(0.0)
            )
        )
    }

    Scaffold(
        containerColor = MaterialTheme.colorScheme.background,
        topBar = {
            val pageTitle = when (currentPage) {
                0 -> "صفحه ۱: ثبت پروژه و اقلام"
                1 -> "صفحه ۲: جزئیات و مبلغ کل پروژه‌ها"
                2 -> "صفحه ۳: جدول ۵ ستونه قیمت‌ها"
                else -> "صفحه ۴: اکسل، ترانس، آرایش و اضافی"
            }
            TopAppBar(
                title = { Text(pageTitle, fontWeight = FontWeight.Bold) },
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
                val itemColors = NavigationBarItemDefaults.colors(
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
                    colors = itemColors
                )
                NavigationBarItem(
                    selected = currentPage == 1,
                    onClick = { currentPage = 1 },
                    icon = { Icon(Icons.Default.FolderSpecial, contentDescription = null) },
                    label = { Text("۲") },
                    colors = itemColors
                )
                NavigationBarItem(
                    selected = currentPage == 2,
                    onClick = { currentPage = 2 },
                    icon = { Icon(Icons.AutoMirrored.Filled.ListAlt, contentDescription = null) },
                    label = { Text("۳") },
                    colors = itemColors
                )
                NavigationBarItem(
                    selected = currentPage == 3,
                    onClick = { currentPage = 3 },
                    icon = { Icon(Icons.Default.UploadFile, contentDescription = null) },
                    label = { Text("۴") },
                    colors = itemColors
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
                0 -> Page1ProjectBuilderScreen(
                    bannerText = bannerText,
                    transformerNames = transformerNames,
                    lineNames = lineNames,
                    extraCatalog = extraCatalog,
                    projects = projects,
                    transformerItemsMap = transformerItemsMap,
                    lineItemsMap = lineItemsMap,
                    priceByName = priceByName,
                    priceByCode = priceByCode,
                    onRegisterProject = { newProject ->
                        projects.add(newProject)
                        selectedProjectIdForPage2 = newProject.id
                        bannerText = "پروژه «${newProject.projectName}» با موفقیت ثبت شد."
                    },
                    onOpenProjectInPage2 = { projId ->
                        selectedProjectIdForPage2 = projId
                        currentPage = 1
                    },
                    onGoToPage4 = { currentPage = 3 }
                )

                1 -> Page2ProjectDetailsScreen(
                    projects = projects,
                    selectedProjectId = selectedProjectIdForPage2,
                    onSelectProject = { selectedProjectIdForPage2 = it },
                    transformerItemsMap = transformerItemsMap,
                    lineItemsMap = lineItemsMap,
                    priceByName = priceByName,
                    priceByCode = priceByCode
                )

                2 -> Page3PriceTableScreen(
                    priceFileLabel = priceFileLabel,
                    priceRows = priceRows,
                    onPickPriceExcel = {
                        importKind = ExcelImportKind.PRICE_5COL
                        excelPicker.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onUpdatePrice = { id, p -> updateCatalogPrice(id, p) }
                )

                3 -> Page4SetupAndExtraScreen(
                    priceFileLabel = priceFileLabel,
                    bannerText = bannerText,
                    priceRows = priceRows,
                    transformerNames = transformerNames,
                    lineNames = lineNames,
                    transformerItemsMap = transformerItemsMap,
                    lineItemsMap = lineItemsMap,
                    extraCatalog = extraCatalog,
                    allGroupColumns = allGroupColumns,
                    matrixRows = matrixRows,
                    onPickPrice5Col = {
                        importKind = ExcelImportKind.PRICE_5COL
                        excelPicker.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onPickTransformer4Col = { tName, all ->
                        importTargetGroup = tName
                        importAllTransformers = all
                        importKind = ExcelImportKind.TRANSFORMER_4COL
                        excelPicker.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onPickLine4Col = { lName ->
                        importTargetGroup = lName
                        importAllTransformers = false
                        importKind = ExcelImportKind.LINE_4COL
                        excelPicker.launch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    },
                    onAddLineName = { newLine ->
                        val clean = newLine.trim()
                        if (clean.isNotEmpty() && !lineNames.contains(clean)) {
                            lineNames.add(clean)
                            lineItemsMap.getOrPut(clean) { mutableStateListOf<FourColItem>() }
                            bannerText = "آرایش خط «$clean» اضافه شد."
                        }
                    },
                    onAddTransformerFourColItem = { tName, code, name, qty ->
                        addFourColItem(transformerItemsMap, tName, code, name, qty)
                    },
                    onAdjustTransformerQty = { tName, itemId, delta ->
                        val list = transformerItemsMap[tName] ?: return@Page4SetupAndExtraScreen
                        val idx = list.indexOfFirst { it.id == itemId }
                        if (idx >= 0) {
                            list[idx] = list[idx].copy(qty = (list[idx].qty + delta).coerceAtLeast(0.0))
                        }
                    },
                    onRemoveTransformerItem = { tName, itemId ->
                        transformerItemsMap[tName]?.removeAll { it.id == itemId }
                    },
                    onAddLineFourColItem = { lName, code, name, qty ->
                        addFourColItem(lineItemsMap, lName, code, name, qty)
                    },
                    onAdjustLineQty = { lName, itemId, delta ->
                        val list = lineItemsMap[lName] ?: return@Page4SetupAndExtraScreen
                        val idx = list.indexOfFirst { it.id == itemId }
                        if (idx >= 0) {
                            list[idx] = list[idx].copy(qty = (list[idx].qty + delta).coerceAtLeast(0.0))
                        }
                    },
                    onRemoveLineItem = { lName, itemId ->
                        lineItemsMap[lName]?.removeAll { it.id == itemId }
                    },
                    onAddExtraCatalogItem = { name, price ->
                        if (name.isNotBlank()) {
                            extraCatalog.add(
                                ExtraCatalogItem(
                                    itemCode = "1",
                                    itemName = name.trim(),
                                    price = parsePrice(price)
                                )
                            )
                            bannerText = "قلم اضافی «${name.trim()}» با کد کالا 1 به لیست اضافی اضافه شد."
                        }
                    },
                    onUpdateCatalogPrice = { id, p -> updateCatalogPrice(id, p) },
                    onExportMatrix = {
                        matrixSaver.launch("خروجی_ترانس_و_آرایش.xlsx")
                    }
                )
            }
        }
    }
}

@Composable
private fun GridCell(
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
private fun Page1ProjectBuilderScreen(
    bannerText: String?,
    transformerNames: List<String>,
    lineNames: List<String>,
    extraCatalog: List<ExtraCatalogItem>,
    projects: List<ProjectRecord>,
    transformerItemsMap: Map<String, List<FourColItem>>,
    lineItemsMap: Map<String, List<FourColItem>>,
    priceByName: Map<String, Double>,
    priceByCode: Map<String, Double>,
    onRegisterProject: (ProjectRecord) -> Unit,
    onOpenProjectInPage2: (String) -> Unit,
    onGoToPage4: () -> Unit
) {
    var projectTitle by remember { mutableStateOf("") }

    // ترانس و تعداد آن برای پروژه
    var selectedTransformer by remember { mutableStateOf(transformerNames.first()) }
    var transMenuExpanded by remember { mutableStateOf(false) }
    var transformerQtyText by remember { mutableStateOf("1") }

    // آرایش خط و تعداد آن برای پروژه
    var selectedLine by remember(lineNames) { mutableStateOf(lineNames.firstOrNull() ?: "1F") }
    var lineMenuExpanded by remember { mutableStateOf(false) }
    var lineQtyText by remember { mutableStateOf("1") }
    val stagedLines = remember { mutableStateListOf<ProjectLineSelection>() }

    // سایر اقلام (از لیست اضافی صفحه ۴ با کد کالا 1 یا دستی با کد کالا 1)
    var extraMenuExpanded by remember { mutableStateOf(false) }
    var manualExtraName by remember { mutableStateOf("") }
    var manualExtraPrice by remember { mutableStateOf("") }
    var manualExtraQty by remember { mutableStateOf("1") }
    val stagedExtras = remember { mutableStateListOf<ProjectExtraSelection>() }

    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        if (bannerText != null) {
            item {
                Card(
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondaryContainer),
                    border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary),
                    modifier = Modifier.fillMaxWidth()
                ) {
                    Text(
                        text = bannerText,
                        modifier = Modifier.padding(10.dp),
                        style = MaterialTheme.typography.bodySmall,
                        color = MaterialTheme.colorScheme.onSecondaryContainer
                    )
                }
            }
        }

        // فرم ثبت پروژه جدید در صفحه ۱
        item {
            Card(
                modifier = Modifier.fillMaxWidth(),
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                border = BorderStroke(1.5.dp, MaterialTheme.colorScheme.primary)
            ) {
                Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(8.dp)) {
                    Text(
                        "ثبت پروژه جدید و تعیین ترانس، آرایش خط و سایر اقلام",
                        fontWeight = FontWeight.Bold,
                        color = MaterialTheme.colorScheme.primary
                    )

                    OutlinedTextField(
                        value = projectTitle,
                        onValueChange = { projectTitle = it },
                        label = { Text("نام یا عنوان پروژه") },
                        singleLine = true,
                        modifier = Modifier.fillMaxWidth()
                    )

                    // انتخاب ترانس و تعداد آن
                    Row(
                        modifier = Modifier.fillMaxWidth(),
                        horizontalArrangement = Arrangement.spacedBy(8.dp),
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Box(modifier = Modifier.weight(1.4f)) {
                            OutlinedButton(
                                onClick = { transMenuExpanded = true },
                                modifier = Modifier.fillMaxWidth(),
                                colors = ButtonDefaults.outlinedButtonColors(
                                    containerColor = Color.White,
                                    contentColor = MaterialTheme.colorScheme.primary
                                )
                            ) {
                                Text("ترانس: $selectedTransformer", maxLines = 1, overflow = TextOverflow.Ellipsis)
                            }
                            DropdownMenu(
                                expanded = transMenuExpanded,
                                onDismissRequest = { transMenuExpanded = false }
                            ) {
                                transformerNames.forEach { t ->
                                    DropdownMenuItem(
                                        text = { Text(t) },
                                        onClick = {
                                            selectedTransformer = t
                                            transMenuExpanded = false
                                        }
                                    )
                                }
                            }
                        }

                        OutlinedTextField(
                            value = transformerQtyText,
                            onValueChange = { transformerQtyText = it },
                            label = { Text("تعداد ترانس") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                            singleLine = true,
                            modifier = Modifier.weight(0.8f)
                        )
                    }

                    // انتخاب آرایش خط و تعداد آن
                    Row(
                        modifier = Modifier.fillMaxWidth(),
                        horizontalArrangement = Arrangement.spacedBy(8.dp),
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Box(modifier = Modifier.weight(1.2f)) {
                            OutlinedButton(
                                onClick = { lineMenuExpanded = true },
                                modifier = Modifier.fillMaxWidth(),
                                colors = ButtonDefaults.outlinedButtonColors(
                                    containerColor = Color.White,
                                    contentColor = MaterialTheme.colorScheme.primary
                                )
                            ) {
                                Text("آرایش: $selectedLine", maxLines = 1, overflow = TextOverflow.Ellipsis)
                            }
                            DropdownMenu(
                                expanded = lineMenuExpanded,
                                onDismissRequest = { lineMenuExpanded = false }
                            ) {
                                lineNames.forEach { l ->
                                    DropdownMenuItem(
                                        text = { Text(l) },
                                        onClick = {
                                            selectedLine = l
                                            lineMenuExpanded = false
                                        }
                                    )
                                }
                            }
                        }

                        OutlinedTextField(
                            value = lineQtyText,
                            onValueChange = { lineQtyText = it },
                            label = { Text("تعداد آرایش") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                            singleLine = true,
                            modifier = Modifier.weight(0.8f)
                        )

                        Button(
                            onClick = {
                                val q = parseNum(lineQtyText, 1.0).coerceAtLeast(0.0)
                                val idx = stagedLines.indexOfFirst { it.lineName == selectedLine }
                                if (idx >= 0) {
                                    stagedLines[idx] = ProjectLineSelection(selectedLine, q)
                                } else {
                                    stagedLines.add(ProjectLineSelection(selectedLine, q))
                                }
                            },
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.secondary,
                                contentColor = MaterialTheme.colorScheme.onSecondary
                            )
                        ) {
                            Text("ثبت خط", fontWeight = FontWeight.Bold)
                        }
                    }

                    stagedLines.forEachIndexed { idx, lSel ->
                        Row(
                            modifier = Modifier
                                .fillMaxWidth()
                                .background(Color.White)
                                .border(0.7.dp, GridBorderColor)
                                .padding(horizontal = 10.dp, vertical = 6.dp),
                            horizontalArrangement = Arrangement.SpaceBetween,
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Text(
                                "آرایش خط ${lSel.lineName} — تعداد: ${formatQty(lSel.count)}",
                                style = MaterialTheme.typography.bodySmall,
                                fontWeight = FontWeight.SemiBold
                            )
                            IconButton(
                                onClick = { stagedLines.removeAt(idx) },
                                modifier = Modifier.size(26.dp)
                            ) {
                                Icon(Icons.Default.Delete, contentDescription = null, tint = BluePrimary)
                            }
                        }
                    }

                    // بخش سایر اقلام (کد کالا ثابت = 1)
                    Text(
                        "سایر اقلام پروژه (کد کالا: 1)",
                        fontWeight = FontWeight.Bold,
                        style = MaterialTheme.typography.bodyMedium,
                        color = MaterialTheme.colorScheme.primary
                    )

                    if (extraCatalog.isNotEmpty()) {
                        Box(modifier = Modifier.fillMaxWidth()) {
                            OutlinedButton(
                                onClick = { extraMenuExpanded = true },
                                modifier = Modifier.fillMaxWidth(),
                                colors = ButtonDefaults.outlinedButtonColors(
                                    containerColor = YellowContainer,
                                    contentColor = OnYellowContainer
                                )
                            ) {
                                Text("انتخاب از لیست اضافی صفحه ۴ (${extraCatalog.size} قلم)")
                            }
                            DropdownMenu(
                                expanded = extraMenuExpanded,
                                onDismissRequest = { extraMenuExpanded = false }
                            ) {
                                extraCatalog.forEach { ex ->
                                    DropdownMenuItem(
                                        text = { Text("[کد ${ex.itemCode}] ${ex.itemName} — ${formatToman(ex.price)} تومان") },
                                        onClick = {
                                            manualExtraName = ex.itemName
                                            manualExtraPrice = ex.price.toLong().toString()
                                            extraMenuExpanded = false
                                        }
                                    )
                                }
                            }
                        }
                    } else {
                        TextButton(onClick = onGoToPage4) {
                            Text("لیست اضافی خالی است — برای افزودن به صفحه ۴ بروید")
                        }
                    }

                    Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(6.dp)) {
                        OutlinedTextField(
                            value = manualExtraName,
                            onValueChange = { manualExtraName = it },
                            label = { Text("نام قلم اضافی") },
                            singleLine = true,
                            modifier = Modifier.weight(1.4f)
                        )
                        OutlinedTextField(
                            value = manualExtraQty,
                            onValueChange = { manualExtraQty = it },
                            label = { Text("تعداد") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                            singleLine = true,
                            modifier = Modifier.weight(0.7f)
                        )
                    }

                    Row(
                        modifier = Modifier.fillMaxWidth(),
                        horizontalArrangement = Arrangement.spacedBy(6.dp),
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        OutlinedTextField(
                            value = manualExtraPrice,
                            onValueChange = { manualExtraPrice = it },
                            label = { Text("قیمت (تومان)") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                            singleLine = true,
                            modifier = Modifier.weight(1f)
                        )
                        Button(
                            onClick = {
                                if (manualExtraName.isNotBlank()) {
                                    stagedExtras.add(
                                        ProjectExtraSelection(
                                            item = ExtraCatalogItem(
                                                itemCode = "1",
                                                itemName = manualExtraName.trim(),
                                                price = parsePrice(manualExtraPrice)
                                            ),
                                            qty = parseNum(manualExtraQty, 1.0).coerceAtLeast(0.0)
                                        )
                                    )
                                    manualExtraName = ""
                                    manualExtraPrice = ""
                                    manualExtraQty = "1"
                                }
                            },
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.secondary,
                                contentColor = MaterialTheme.colorScheme.onSecondary
                            )
                        ) {
                            Icon(Icons.Default.Add, contentDescription = null, modifier = Modifier.size(18.dp))
                            Spacer(modifier = Modifier.width(4.dp))
                            Text("افزودن قلم", fontWeight = FontWeight.Bold)
                        }
                    }

                    stagedExtras.forEachIndexed { idx, exSel ->
                        Row(
                            modifier = Modifier
                                .fillMaxWidth()
                                .background(YellowContainer)
                                .border(0.7.dp, YellowAccent)
                                .padding(horizontal = 10.dp, vertical = 6.dp),
                            horizontalArrangement = Arrangement.SpaceBetween,
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Text(
                                "[کد ${exSel.item.itemCode}] ${exSel.item.itemName} × ${formatQty(exSel.qty)} (${formatToman(exSel.item.price)} تومان)",
                                style = MaterialTheme.typography.bodySmall,
                                color = OnYellowContainer,
                                modifier = Modifier.weight(1f)
                            )
                            IconButton(
                                onClick = { stagedExtras.removeAt(idx) },
                                modifier = Modifier.size(26.dp)
                            ) {
                                Icon(Icons.Default.Delete, contentDescription = null, tint = BluePrimary)
                            }
                        }
                    }

                    // دکمه ثبت نهایی پروژه
                    Button(
                        onClick = {
                            val finalTitle = projectTitle.trim().ifEmpty { "پروژه ${projects.size + 1}" }
                            val tCount = parseNum(transformerQtyText, 1.0).coerceAtLeast(0.0)
                            val linesSnapshot = stagedLines.toList().ifEmpty {
                                listOf(
                                    ProjectLineSelection(
                                        lineName = selectedLine,
                                        count = parseNum(lineQtyText, 1.0).coerceAtLeast(0.0)
                                    )
                                )
                            }
                            onRegisterProject(
                                ProjectRecord(
                                    projectName = finalTitle,
                                    transformerName = selectedTransformer,
                                    transformerCount = tCount,
                                    lines = linesSnapshot,
                                    extraItems = stagedExtras.toList()
                                )
                            )
                            projectTitle = ""
                            stagedLines.clear()
                            stagedExtras.clear()
                        },
                        modifier = Modifier.fillMaxWidth(),
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.primary,
                            contentColor = MaterialTheme.colorScheme.onPrimary
                        )
                    ) {
                        Icon(Icons.Default.CheckCircle, contentDescription = null)
                        Spacer(modifier = Modifier.width(6.dp))
                        Text("ثبت پروژه در صفحه اول", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }

        // نمایش پروژه‌های ثبت‌شده در همان صفحه ۱
        if (projects.isNotEmpty()) {
            item {
                Text(
                    "پروژه‌های ثبت‌شده (${projects.size}):",
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.primary
                )
            }

            itemsIndexed(projects, key = { _, p -> p.id }) { idx, proj ->
                val resolved = resolveProjectRows(
                    project = proj,
                    transformerItems = transformerItemsMap,
                    lineItems = lineItemsMap,
                    priceByName = priceByName,
                    priceByCode = priceByCode
                )
                val projTotal = resolved.sumOf { it.totalPrice }
                val linesSummary = proj.lines.joinToString(" ، ") { "${it.lineName} (${formatQty(it.count)})" }

                Card(
                    modifier = Modifier
                        .fillMaxWidth()
                        .clickable { onOpenProjectInPage2(proj.id) },
                    colors = CardDefaults.cardColors(containerColor = Color.White),
                    border = BorderStroke(1.5.dp, MaterialTheme.colorScheme.secondary)
                ) {
                    Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(4.dp)) {
                        Row(
                            modifier = Modifier.fillMaxWidth(),
                            horizontalArrangement = Arrangement.SpaceBetween,
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Text(
                                "${idx + 1}. ${proj.projectName}",
                                fontWeight = FontWeight.Bold,
                                color = MaterialTheme.colorScheme.primary
                            )
                            Text(
                                "${formatToman(projTotal)} تومان",
                                fontWeight = FontWeight.Bold,
                                color = OnYellowContainer,
                                modifier = Modifier
                                    .background(YellowContainer)
                                    .padding(horizontal = 8.dp, vertical = 2.dp)
                            )
                        }
                        Text(
                            "ترانس: ${proj.transformerName} × ${formatQty(proj.transformerCount)}",
                            style = MaterialTheme.typography.bodySmall
                        )
                        Text(
                            "آرایش خط: $linesSummary",
                            style = MaterialTheme.typography.bodySmall
                        )
                        Text(
                            "سایر اقلام (کد ۱): ${proj.extraItems.size} قلم | کل اقلام محاسبه‌شده: ${resolved.size} ردیف",
                            style = MaterialTheme.typography.bodySmall,
                            color = MaterialTheme.colorScheme.primary
                        )
                    }
                }
            }
        }
    }
}

@Composable
private fun Page2ProjectDetailsScreen(
    projects: List<ProjectRecord>,
    selectedProjectId: String?,
    onSelectProject: (String) -> Unit,
    transformerItemsMap: Map<String, List<FourColItem>>,
    lineItemsMap: Map<String, List<FourColItem>>,
    priceByName: Map<String, Double>,
    priceByCode: Map<String, Double>
) {
    val activeProject = projects.find { it.id == selectedProjectId } ?: projects.firstOrNull()
    val hScroll = rememberScrollState()

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        Text(
            "برای مشاهده اقلام کلی و مبلغ کل هر پروژه روی آن کلیک کنید:",
            fontWeight = FontWeight.Bold,
            color = MaterialTheme.colorScheme.primary
        )

        if (projects.isEmpty()) {
            Card(
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                modifier = Modifier.fillMaxWidth()
            ) {
                Text(
                    "هنوز پروژه‌ای در صفحه ۱ ثبت نشده است.",
                    modifier = Modifier.padding(16.dp)
                )
            }
            return
        }

        Row(
            modifier = Modifier
                .fillMaxWidth()
                .horizontalScroll(rememberScrollState()),
            horizontalArrangement = Arrangement.spacedBy(8.dp)
        ) {
            projects.forEach { proj ->
                val isSel = activeProject?.id == proj.id
                FilterChip(
                    selected = isSel,
                    onClick = { onSelectProject(proj.id) },
                    label = { Text(proj.projectName, fontWeight = FontWeight.Bold) },
                    colors = FilterChipDefaults.filterChipColors(
                        selectedContainerColor = MaterialTheme.colorScheme.secondary,
                        selectedLabelColor = MaterialTheme.colorScheme.onSecondary,
                        containerColor = MaterialTheme.colorScheme.primaryContainer,
                        labelColor = MaterialTheme.colorScheme.onPrimaryContainer
                    )
                )
            }
        }

        if (activeProject != null) {
            val resolvedRows = resolveProjectRows(
                project = activeProject,
                transformerItems = transformerItemsMap,
                lineItems = lineItemsMap,
                priceByName = priceByName,
                priceByCode = priceByCode
            )
            val grandTotal = resolvedRows.sumOf { it.totalPrice }

            Card(
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
                modifier = Modifier.fillMaxWidth()
            ) {
                Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(4.dp)) {
                    Text(
                        "پروژه: ${activeProject.projectName}",
                        fontWeight = FontWeight.Bold,
                        color = MaterialTheme.colorScheme.onSecondary
                    )
                    Text(
                        "مبلغ کلی پروژه: ${formatToman(grandTotal)} تومان",
                        fontWeight = FontWeight.Bold,
                        style = MaterialTheme.typography.titleMedium,
                        color = MaterialTheme.colorScheme.onSecondary
                    )
                }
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
                            GridCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                            GridCell("منبع", 160.dp, GridHeaderBg, Color.White, bold = true)
                            GridCell("کد کالا", 95.dp, GridHeaderBg, Color.White, bold = true)
                            GridCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                            GridCell("تعداد", 85.dp, GridHeaderBg, Color.White, bold = true)
                            GridCell("فی (تومان)", 115.dp, GridHeaderBg, Color.White, bold = true)
                            GridCell("مبلغ کل", 125.dp, GridHeaderBg, Color.White, bold = true)
                        }
                    }

                    itemsIndexed(resolvedRows) { idx, r ->
                        val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                        Row {
                            GridCell((idx + 1).toString(), 55.dp, BlueContainer, OnBlueContainer, bold = true)
                            GridCell(r.source, 160.dp, bg, OnBlueContainer)
                            GridCell(r.itemCode, 95.dp, bg, OnBlueContainer)
                            GridCell(r.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                            GridCell(formatQty(r.qty), 85.dp, YellowContainer, OnYellowContainer, bold = true)
                            GridCell(formatToman(r.unitPrice), 115.dp, bg, OnBlueContainer)
                            GridCell(formatToman(r.totalPrice), 125.dp, bg, BluePrimary, bold = true)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page3PriceTableScreen(
    priceFileLabel: String,
    priceRows: List<PriceRow>,
    onPickPriceExcel: () -> Unit,
    onUpdatePrice: (String, Double) -> Unit
) {
    val hScroll = rememberScrollState()
    var editingRow by remember { mutableStateOf<PriceRow?>(null) }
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
                    onUpdatePrice(cur.id, parsePrice(priceInput))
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

        Text(
            "وضعیت: $priceFileLabel (${priceRows.size} قلم)",
            style = MaterialTheme.typography.bodySmall,
            color = MaterialTheme.colorScheme.primary
        )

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
                        GridCell("ردیف", 60.dp, GridHeaderBg, Color.White, bold = true)
                        GridCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                        GridCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                        GridCell("واحد", 75.dp, GridHeaderBg, Color.White, bold = true)
                        GridCell("قیمت", 125.dp, GridHeaderBg, Color.White, bold = true)
                        GridCell("ویرایش", 70.dp, GridHeaderBg, Color.White, bold = true)
                    }
                }
                itemsIndexed(priceRows, key = { _, it -> it.id }) { idx, row ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    val editAction = {
                        editingRow = row
                        priceInput = row.price.toLong().toString()
                    }
                    Row(verticalAlignment = Alignment.CenterVertically) {
                        GridCell(row.rowNumber, 60.dp, BlueContainer, OnBlueContainer, bold = true)
                        GridCell(row.itemCode, 100.dp, bg, OnBlueContainer)
                        GridCell(row.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                        GridCell(row.unit, 75.dp, bg, OnBlueContainer)
                        GridCell(formatToman(row.price), 125.dp, YellowContainer, OnYellowContainer, bold = true, onClick = editAction)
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
private fun Page4SetupAndExtraScreen(
    priceFileLabel: String,
    bannerText: String?,
    priceRows: List<PriceRow>,
    transformerNames: List<String>,
    lineNames: List<String>,
    transformerItemsMap: MutableMap<String, MutableList<FourColItem>>,
    lineItemsMap: MutableMap<String, MutableList<FourColItem>>,
    extraCatalog: List<ExtraCatalogItem>,
    allGroupColumns: List<String>,
    matrixRows: List<MatrixRow>,
    onPickPrice5Col: () -> Unit,
    onPickTransformer4Col: (tName: String, all: Boolean) -> Unit,
    onPickLine4Col: (lName: String) -> Unit,
    onAddLineName: (String) -> Unit,
    onAddTransformerFourColItem: (tName: String, code: String, name: String, qty: Double) -> Unit,
    onAdjustTransformerQty: (tName: String, itemId: String, delta: Double) -> Unit,
    onRemoveTransformerItem: (tName: String, itemId: String) -> Unit,
    onAddLineFourColItem: (lName: String, code: String, name: String, qty: Double) -> Unit,
    onAdjustLineQty: (lName: String, itemId: String, delta: Double) -> Unit,
    onRemoveLineItem: (lName: String, itemId: String) -> Unit,
    onAddExtraCatalogItem: (name: String, price: String) -> Unit,
    onUpdateCatalogPrice: (id: String, newPrice: Double) -> Unit,
    onExportMatrix: () -> Unit
) {
    var activeTab by remember { mutableIntStateOf(0) } // 0: ترانس‌ها، 1: آرایش خط، 2: لیست اضافی، 3: قیمت ۵ ستونه و خروجی اکسل
    val hScroll = rememberScrollState()

    val expandedTrans = remember { mutableStateMapOf<String, Boolean>() }
    val expandedLines = remember { mutableStateMapOf<String, Boolean>() }

    var newLineInput by remember { mutableStateOf("") }
    var extraNameInput by remember { mutableStateOf("") }
    var extraPriceInput by remember { mutableStateOf("") }

    var editingPriceRow by remember { mutableStateOf<PriceRow?>(null) }
    var editPriceText by remember { mutableStateOf("") }

    if (editingPriceRow != null) {
        val target = editingPriceRow!!
        AlertDialog(
            onDismissRequest = { editingPriceRow = null },
            title = { Text("تغییر قیمت: ${target.itemName}", fontWeight = FontWeight.Bold) },
            text = {
                OutlinedTextField(
                    value = editPriceText,
                    onValueChange = { editPriceText = it },
                    label = { Text("قیمت جدید (تومان)") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                    singleLine = true
                )
            },
            confirmButton = {
                Button(onClick = {
                    onUpdateCatalogPrice(target.id, parsePrice(editPriceText))
                    editingPriceRow = null
                }) { Text("ذخیره") }
            },
            dismissButton = {
                TextButton(onClick = { editingPriceRow = null }) { Text("انصراف") }
            }
        )
    }

    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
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
                        "خروجی ماتریسی کل",
                        fontWeight = FontWeight.Bold,
                        color = MaterialTheme.colorScheme.onSecondary
                    )
                    Button(
                        onClick = onExportMatrix,
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.primary,
                            contentColor = MaterialTheme.colorScheme.onPrimary
                        )
                    ) {
                        Icon(Icons.Default.Download, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(6.dp))
                        Text("خروجی اکسل", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }

        if (bannerText != null) {
            item {
                Text(
                    text = bannerText,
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

        item {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .horizontalScroll(rememberScrollState()),
                horizontalArrangement = Arrangement.spacedBy(6.dp)
            ) {
                val tabs = listOf(
                    "ترانس‌ها (۴ ستونه)",
                    "آرایش خط (۴ ستونه)",
                    "لیست اضافی (کد ۱)",
                    "قیمت ۵ ستونه و اکسل"
                )
                tabs.forEachIndexed { i, title ->
                    FilterChip(
                        selected = activeTab == i,
                        onClick = { activeTab = i },
                        label = { Text(title, fontWeight = FontWeight.Bold) },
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

        if (activeTab == 0) {
            item {
                Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                    Button(
                        onClick = { onPickTransformer4Col(transformerNames.first(), true) },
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
                        onClick = onPickPrice5Col,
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
                val isOpen = expandedTrans[tName] ?: false
                val itemsList = transformerItemsMap.getOrPut(tName) { mutableStateListOf<FourColItem>() }

                FourColGroupAccordion(
                    title = tName,
                    countBadge = "${itemsList.size} قلم",
                    expanded = isOpen,
                    importButtonLabel = "وارد کردن اکسل ۴ ستونه برای این ترانس",
                    items = itemsList,
                    onToggle = { expandedTrans[tName] = !isOpen },
                    onImport4Col = { onPickTransformer4Col(tName, false) },
                    onAdjustQty = { id, d ->
                        val idx = itemsList.indexOfFirst { it.id == id }
                        if (idx >= 0) itemsList[idx] = itemsList[idx].copy(qty = (itemsList[idx].qty + d).coerceAtLeast(0.0))
                    },
                    onRemoveItem = { id -> onRemoveTransformerItem(tName, id) },
                    onAddFourColItem = { code, name, qty ->
                        onAddTransformerFourColItem(tName, code, name, qty)
                    }
                )
            }
        }

        if (activeTab == 1) {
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
                            value = newLineInput,
                            onValueChange = { newLineInput = it },
                            label = { Text("آرایش خط جدید (مثلاً 3F-2)") },
                            singleLine = true,
                            modifier = Modifier.weight(1f)
                        )
                        Button(
                            onClick = {
                                if (newLineInput.isNotBlank()) {
                                    onAddLineName(newLineInput)
                                    newLineInput = ""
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
                val itemsList = lineItemsMap.getOrPut(lName) { mutableStateListOf<FourColItem>() }

                FourColGroupAccordion(
                    title = "آرایش خط: $lName",
                    countBadge = "${itemsList.size} قلم",
                    expanded = isOpen,
                    importButtonLabel = "وارد کردن اکسل ۴ ستونه برای این آرایش خط",
                    items = itemsList,
                    onToggle = { expandedLines[lName] = !isOpen },
                    onImport4Col = { onPickLine4Col(lName) },
                    onAdjustQty = { id, d ->
                        val idx = itemsList.indexOfFirst { it.id == id }
                        if (idx >= 0) itemsList[idx] = itemsList[idx].copy(qty = (itemsList[idx].qty + d).coerceAtLeast(0.0))
                    },
                    onRemoveItem = { id -> onRemoveLineItem(lName, id) },
                    onAddFourColItem = { code, name, qty ->
                        onAddLineFourColItem(lName, code, name, qty)
                    }
                )
            }
        }

        if (activeTab == 2) {
            item {
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                    border = BorderStroke(1.5.dp, MaterialTheme.colorScheme.secondary)
                ) {
                    Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(8.dp)) {
                        Text(
                            "لیست اضافی (کد کالا خودکار روی 1 تنظیم می‌شود)",
                            fontWeight = FontWeight.Bold,
                            color = MaterialTheme.colorScheme.primary
                        )

                        OutlinedTextField(
                            value = extraNameInput,
                            onValueChange = { extraNameInput = it },
                            label = { Text("نام کالا") },
                            singleLine = true,
                            modifier = Modifier.fillMaxWidth()
                        )

                        OutlinedTextField(
                            value = extraPriceInput,
                            onValueChange = { extraPriceInput = it },
                            label = { Text("قیمت (تومان)") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                            singleLine = true,
                            modifier = Modifier.fillMaxWidth()
                        )

                        Button(
                            onClick = {
                                if (extraNameInput.isNotBlank()) {
                                    onAddExtraCatalogItem(extraNameInput, extraPriceInput)
                                    extraNameInput = ""
                                    extraPriceInput = ""
                                }
                            },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.secondary,
                                contentColor = MaterialTheme.colorScheme.onSecondary
                            )
                        ) {
                            Icon(Icons.Default.Add, contentDescription = null)
                            Spacer(modifier = Modifier.width(6.dp))
                            Text("ثبت در لیست اضافی (با کد کالا 1)", fontWeight = FontWeight.Bold)
                        }
                    }
                }
            }

            itemsIndexed(extraCatalog, key = { _, it -> it.id }) { idx, ex ->
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = Color.White),
                    border = BorderStroke(1.dp, GridBorderColor)
                ) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(10.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Text(
                            "${idx + 1}. [کد کالا: ${ex.itemCode}] ${ex.itemName} — ${formatToman(ex.price)} تومان",
                            style = MaterialTheme.typography.bodySmall,
                            fontWeight = FontWeight.SemiBold
                        )
                    }
                }
            }
        }

        if (activeTab == 3) {
            item {
                Button(
                    onClick = onPickPrice5Col,
                    modifier = Modifier.fillMaxWidth(),
                    colors = ButtonDefaults.buttonColors(
                        containerColor = MaterialTheme.colorScheme.secondary,
                        contentColor = MaterialTheme.colorScheme.onSecondary
                    )
                ) {
                    Icon(Icons.Default.UploadFile, contentDescription = null)
                    Spacer(modifier = Modifier.width(6.dp))
                    Text("بارگذاری اکسل ۵ ستونه قیمت (برای محاسبه مبلغ کل)", fontWeight = FontWeight.Bold)
                }
                Spacer(modifier = Modifier.height(4.dp))
                Text(
                    "فایل قیمت: $priceFileLabel (${priceRows.size} ردیف)",
                    style = MaterialTheme.typography.bodySmall,
                    color = MaterialTheme.colorScheme.primary
                )
                Spacer(modifier = Modifier.height(6.dp))

                Box(
                    modifier = Modifier
                        .fillMaxWidth()
                        .height(250.dp)
                        .border(1.dp, MaterialTheme.colorScheme.primary)
                        .background(Color.White)
                        .horizontalScroll(hScroll)
                ) {
                    LazyColumn {
                        item {
                            Row {
                                GridCell("ردیف", 60.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("واحد", 75.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("قیمت", 125.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("ویرایش", 70.dp, GridHeaderBg, Color.White, bold = true)
                            }
                        }
                        itemsIndexed(priceRows, key = { _, it -> it.id }) { idx, row ->
                            val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                            val openEdit = {
                                editingPriceRow = row
                                editPriceText = row.price.toLong().toString()
                            }
                            Row(verticalAlignment = Alignment.CenterVertically) {
                                GridCell(row.rowNumber, 60.dp, BlueContainer, OnBlueContainer, bold = true)
                                GridCell(row.itemCode, 100.dp, bg, OnBlueContainer)
                                GridCell(row.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                                GridCell(row.unit, 75.dp, bg, OnBlueContainer)
                                GridCell(formatToman(row.price), 125.dp, YellowContainer, OnYellowContainer, bold = true, onClick = openEdit)
                                Box(
                                    modifier = Modifier
                                        .width(70.dp)
                                        .height(42.dp)
                                        .background(bg)
                                        .border(0.7.dp, GridBorderColor),
                                    contentAlignment = Alignment.Center
                                ) {
                                    IconButton(onClick = openEdit, modifier = Modifier.size(32.dp)) {
                                        Icon(Icons.Default.Edit, contentDescription = null, tint = BluePrimary)
                                    }
                                }
                            }
                        }
                    }
                }

                Spacer(modifier = Modifier.height(10.dp))

                Button(
                    onClick = onExportMatrix,
                    modifier = Modifier.fillMaxWidth(),
                    colors = ButtonDefaults.buttonColors(
                        containerColor = MaterialTheme.colorScheme.primary,
                        contentColor = MaterialTheme.colorScheme.onPrimary
                    )
                ) {
                    Icon(Icons.Default.Download, contentDescription = null)
                    Spacer(modifier = Modifier.width(6.dp))
                    Text("خروجی اکسل ماتریسی (۳ ستون اول + ستون ترانس و آرایش)", fontWeight = FontWeight.Bold)
                }

                Spacer(modifier = Modifier.height(6.dp))

                Box(
                    modifier = Modifier
                        .fillMaxWidth()
                        .height(260.dp)
                        .border(1.dp, MaterialTheme.colorScheme.primary)
                        .background(Color.White)
                        .horizontalScroll(hScroll)
                ) {
                    LazyColumn {
                        item {
                            Row {
                                GridCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("کد کالا", 100.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("نام کالا", 190.dp, GridHeaderBg, Color.White, bold = true)
                                allGroupColumns.forEach { col ->
                                    GridCell(col, 95.dp, GridHeaderBg, Color.White, bold = true)
                                }
                            }
                        }
                        itemsIndexed(matrixRows) { idx, mRow ->
                            val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                            Row {
                                GridCell(mRow.rowNumber, 55.dp, BlueContainer, OnBlueContainer, bold = true)
                                GridCell(mRow.itemCode, 100.dp, bg, OnBlueContainer)
                                GridCell(mRow.itemName, 190.dp, bg, OnBlueContainer, bold = true)
                                allGroupColumns.forEach { col ->
                                    val q = mRow.qtyByGroup[col] ?: 0.0
                                    GridCell(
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
private fun FourColGroupAccordion(
    title: String,
    countBadge: String,
    expanded: Boolean,
    importButtonLabel: String,
    items: List<FourColItem>,
    onToggle: () -> Unit,
    onImport4Col: () -> Unit,
    onAdjustQty: (String, Double) -> Unit,
    onRemoveItem: (String) -> Unit,
    onAddFourColItem: (code: String, name: String, qty: Double) -> Unit
) {
    val hScroll = rememberScrollState()
    var codeInput by remember { mutableStateOf("") }
    var nameInput by remember { mutableStateOf("") }
    var qtyInput by remember { mutableStateOf("1") }

    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
        border = BorderStroke(
            width = if (expanded) 2.dp else 1.dp,
            color = if (expanded) MaterialTheme.colorScheme.secondary else MaterialTheme.colorScheme.primary.copy(alpha = 0.4f)
        )
    ) {
        Column(modifier = Modifier.fillMaxWidth()) {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .clickable(onClick = onToggle)
                    .padding(12.dp),
                horizontalArrangement = Arrangement.SpaceBetween,
                verticalAlignment = Alignment.CenterVertically
            ) {
                Text(
                    "$title ($countBadge)",
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.primary,
                    modifier = Modifier.weight(1f)
                )
                Icon(
                    if (expanded) Icons.Default.ExpandLess else Icons.Default.ExpandMore,
                    contentDescription = null,
                    tint = MaterialTheme.colorScheme.primary
                )
            }

            AnimatedVisibility(visible = expanded) {
                Column(
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(start = 10.dp, end = 10.dp, bottom = 12.dp),
                    verticalArrangement = Arrangement.spacedBy(8.dp)
                ) {
                    OutlinedButton(
                        onClick = onImport4Col,
                        modifier = Modifier.fillMaxWidth(),
                        colors = ButtonDefaults.outlinedButtonColors(
                            containerColor = YellowContainer,
                            contentColor = OnYellowContainer
                        )
                    ) {
                        Icon(Icons.Default.UploadFile, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(6.dp))
                        Text(importButtonLabel, fontWeight = FontWeight.Bold)
                    }

                    // جدول ۴ ستونه اقلام ترانس یا آرایش خط (بدون نیاز به قیمت)
                    Box(
                        modifier = Modifier
                            .fillMaxWidth()
                            .border(1.dp, MaterialTheme.colorScheme.primary)
                            .background(Color.White)
                            .horizontalScroll(hScroll)
                    ) {
                        Column {
                            Row {
                                GridCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("کد کالا", 95.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("نام کالا", 180.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("تعداد (- / +)", 135.dp, GridHeaderBg, Color.White, bold = true)
                                GridCell("حذف", 60.dp, GridHeaderBg, Color.White, bold = true)
                            }

                            items.forEachIndexed { idx, item ->
                                val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                                Row(verticalAlignment = Alignment.CenterVertically) {
                                    GridCell(item.rowNumber, 55.dp, BlueContainer, OnBlueContainer, bold = true)
                                    GridCell(item.itemCode, 95.dp, bg, OnBlueContainer)
                                    GridCell(item.itemName, 180.dp, bg, OnBlueContainer, bold = true)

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

                                    Box(
                                        modifier = Modifier
                                            .width(60.dp)
                                            .height(42.dp)
                                            .background(bg)
                                            .border(0.7.dp, GridBorderColor),
                                        contentAlignment = Alignment.Center
                                    ) {
                                        IconButton(onClick = { onRemoveItem(item.id) }, modifier = Modifier.size(30.dp)) {
                                            Icon(Icons.Default.Delete, contentDescription = null, tint = BluePrimary, modifier = Modifier.size(17.dp))
                                        }
                                    }
                                }
                            }
                        }
                    }

                    // افزودن قلم با کد کالا یا نام کالا و تعداد (بدون نیاز به قیمت)
                    Row(
                        modifier = Modifier.fillMaxWidth(),
                        horizontalArrangement = Arrangement.spacedBy(6.dp),
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        OutlinedTextField(
                            value = codeInput,
                            onValueChange = { codeInput = it },
                            label = { Text("کد کالا") },
                            singleLine = true,
                            modifier = Modifier.weight(0.85f)
                        )
                        OutlinedTextField(
                            value = nameInput,
                            onValueChange = { nameInput = it },
                            label = { Text("نام کالا") },
                            singleLine = true,
                            modifier = Modifier.weight(1.3f)
                        )
                        OutlinedTextField(
                            value = qtyInput,
                            onValueChange = { qtyInput = it },
                            label = { Text("تعداد") },
                            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                            singleLine = true,
                            modifier = Modifier.weight(0.75f)
                        )
                    }

                    Button(
                        onClick = {
                            if (codeInput.isNotBlank() || nameInput.isNotBlank()) {
                                onAddFourColItem(
                                    codeInput,
                                    nameInput,
                                    parseNum(qtyInput, 1.0)
                                )
                                codeInput = ""
                                nameInput = ""
                                qtyInput = "1"
                            }
                        },
                        modifier = Modifier.fillMaxWidth(),
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.primary,
                            contentColor = MaterialTheme.colorScheme.onPrimary
                        )
                    ) {
                        Icon(Icons.Default.Add, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(4.dp))
                        Text("افزودن قلم (کد/نام + تعداد)", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }
    }
}
