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

// قلم خوانده‌شده از اکسل (پشتیبانی از ۴ ستون: ردیف، کد کالا، نام کالا، تعداد؛ و در صورت وجود ستون‌های واحد و قیمت هم می‌خواند)
data class CatalogItemRow(
    val id: String = UUID.randomUUID().toString(),
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val qty: Double,
    val unit: String = "عدد",
    val price: Double = 0.0
)

// قلم ثبت‌شده برای یک ترانس یا یک آرایش خط
data class ConfiguredGroupItem(
    val id: String = UUID.randomUUID().toString(),
    val itemCode: String,
    val itemName: String,
    val qty: Double,
    val unit: String = "عدد",
    val unitPrice: Double = 0.0
)

data class OutputEntry(
    val id: String,
    val section: String,
    val subLabel: String,
    val itemCode: String,
    val itemName: String,
    val unit: String,
    val qty: Double,
    val unitPrice: Double,
    val isExtraManual: Boolean = false
) {
    val totalPrice: Double get() = qty * unitPrice
}

private enum class ExcelImportTarget {
    NONE,
    ALL_TRANSFORMERS,
    SINGLE_TRANSFORMER,
    LINE_ARRANGEMENT
}

private object DefaultTypes {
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

// خواندن اکسل ۴ ستونه: [0] ردیف، [1] کد کالا، [2] نام کالا، [3] تعداد
private fun parseFourColumnExcel(context: Context, uri: Uri): Result<List<CatalogItemRow>> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("امکان باز کردن فایل اکسل وجود ندارد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val sheet = wb.getSheetAt(0)
                val formatter = DataFormatter()
                val rows = mutableListOf<CatalogItemRow>()

                for (r in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(r) ?: continue
                    val rowNum = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val name = formatter.formatCellValue(row.getCell(2)).trim()
                    val qtyRaw = formatter.formatCellValue(row.getCell(3)).trim()
                    val qty = parseCleanDouble(qtyRaw, 1.0)

                    // اگر ستون ۵ و ۶ هم مقدار عددی/واحد داشتند بدون الزام بخواند
                    val col4Text = formatter.formatCellValue(row.getCell(4)).trim()
                    val col5Text = formatter.formatCellValue(row.getCell(5)).trim()
                    val unit = if (col4Text.isNotEmpty() && col4Text.toDoubleOrNull() == null) col4Text else "عدد"
                    val price = when {
                        col4Text.toDoubleOrNull() != null -> parseCleanPrice(col4Text)
                        col5Text.toDoubleOrNull() != null -> parseCleanPrice(col5Text)
                        else -> 0.0
                    }

                    if (rowNum.isEmpty() && code.isEmpty() && name.isEmpty()) continue

                    rows.add(
                        CatalogItemRow(
                            rowNumber = rowNum.ifEmpty { r.toString() },
                            itemCode = code.ifEmpty { "-" },
                            itemName = name.ifEmpty { code.ifEmpty { "قلم ${rows.size + 1}" } },
                            qty = if (qty <= 0.0) 1.0 else qty,
                            unit = unit,
                            price = price
                        )
                    )
                }
                rows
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
    var extraOpen by remember { mutableStateOf(false) }

    // لیست اقلام واردشده از اکسل
    val excelItems = remember { mutableStateListOf<CatalogItemRow>() }
    var excelFileName by remember { mutableStateOf("هنوز فایل اکسل انتخاب نشده است") }
    var statusBanner by remember { mutableStateOf<String?>(null) }

    // لیست ثابت ترانس‌ها (بدون امکان افزودن نوع ترانس جدید) و لیست آرایش‌های خط (قابل افزودن)
    val transformerTypes = remember { DefaultTypes.transformers }
    val lineTypes = remember { mutableStateListOf<String>().apply { addAll(DefaultTypes.lineArrangements) } }

    // اقلام تنظیم‌شده برای هر ترانس و برای هر آرایش خط
    val transformerConfigs = remember { mutableStateMapOf<String, MutableList<ConfiguredGroupItem>>() }
    val lineConfigs = remember { mutableStateMapOf<String, MutableList<ConfiguredGroupItem>>() }

    // آخرین لیست ثبت‌شده از ترانس یا آرایش خط برای نمایش فوری پس از ثبت
    val lastRegisteredList = remember { mutableStateListOf<OutputEntry>() }
    var lastRegisteredTitle by remember { mutableStateOf<String?>(null) }

    // خروجی‌های صفحه ۲ و صفحه ۳
    val page2Output = remember { mutableStateListOf<OutputEntry>() }
    val page3TransOutput = remember { mutableStateListOf<OutputEntry>() }

    var importTarget by remember { mutableStateOf(ExcelImportTarget.NONE) }
    var activeSingleTransformerTarget by remember { mutableStateOf(transformerTypes.first()) }
    var activeLineTarget by remember { mutableStateOf(lineTypes.first()) }

    fun saveItemToMap(
        targetMap: MutableMap<String, MutableList<ConfiguredGroupItem>>,
        groupKey: String,
        newItem: ConfiguredGroupItem
    ) {
        val list = targetMap.getOrPut(groupKey) { mutableStateListOf() }
        val existingIdx = list.indexOfFirst { it.itemName.equals(newItem.itemName, ignoreCase = true) }
        if (existingIdx >= 0) {
            list[existingIdx] = newItem
        } else {
            list.add(newItem)
        }
    }

    fun upsertOutputEntry(target: MutableList<OutputEntry>, entry: OutputEntry) {
        val idx = target.indexOfFirst {
            it.itemName == entry.itemName &&
                it.section == entry.section &&
                it.subLabel == entry.subLabel
        }
        if (idx >= 0) {
            val cur = target[idx]
            target[idx] = cur.copy(qty = cur.qty + entry.qty, unitPrice = entry.unitPrice)
        } else {
            target.add(entry)
        }
    }

    fun applyTransformerToOutput(tName: String, multiplier: Double = 1.0) {
        val safeMult = if (multiplier <= 0.0) 1.0 else multiplier
        val configured = transformerConfigs[tName].orEmpty()
        val generated = mutableListOf<OutputEntry>()

        if (configured.isNotEmpty()) {
            configured.forEach { cfg ->
                generated.add(
                    OutputEntry(
                        id = UUID.randomUUID().toString(),
                        section = "ترانس",
                        subLabel = tName,
                        itemCode = cfg.itemCode,
                        itemName = cfg.itemName,
                        unit = cfg.unit,
                        qty = cfg.qty * safeMult,
                        unitPrice = cfg.unitPrice
                    )
                )
            }
            statusBanner = "$tName (${formatQty(safeMult)}): ${configured.size} قلم ثبت و نمایش داده شد."
        } else {
            generated.add(
                OutputEntry(
                    id = UUID.randomUUID().toString(),
                    section = "ترانس",
                    subLabel = tName,
                    itemCode = "-",
                    itemName = tName,
                    unit = "دستگاه",
                    qty = safeMult,
                    unitPrice = 0.0
                )
            )
            statusBanner = "$tName ثبت شد (در صفحه ۴ می‌توانید اقلام این ترانس را تنظیم کنید)."
        }

        lastRegisteredTitle = "لیست ثبت‌شده: $tName"
        lastRegisteredList.clear()
        lastRegisteredList.addAll(generated)

        generated.forEach { item ->
            upsertOutputEntry(page2Output, item)
            upsertOutputEntry(page3TransOutput, item.copy(id = UUID.randomUUID().toString()))
        }
    }

    fun applyLineToOutput(lineName: String, multiplier: Double = 1.0) {
        val safeMult = if (multiplier <= 0.0) 1.0 else multiplier
        val configured = lineConfigs[lineName].orEmpty()
        val generated = mutableListOf<OutputEntry>()

        if (configured.isNotEmpty()) {
            configured.forEach { cfg ->
                generated.add(
                    OutputEntry(
                        id = UUID.randomUUID().toString(),
                        section = "آرایش خط",
                        subLabel = lineName,
                        itemCode = cfg.itemCode,
                        itemName = cfg.itemName,
                        unit = cfg.unit,
                        qty = cfg.qty * safeMult,
                        unitPrice = cfg.unitPrice
                    )
                )
            }
            statusBanner = "آرایش خط $lineName (${formatQty(safeMult)}): ${configured.size} قلم ثبت و نمایش داده شد."
        } else {
            generated.add(
                OutputEntry(
                    id = UUID.randomUUID().toString(),
                    section = "آرایش خط",
                    subLabel = lineName,
                    itemCode = "-",
                    itemName = "آرایش خط $lineName",
                    unit = "مورد",
                    qty = safeMult,
                    unitPrice = 0.0
                )
            )
            statusBanner = "آرایش خط $lineName ثبت شد."
        }

        lastRegisteredTitle = "لیست ثبت‌شده: آرایش خط $lineName"
        lastRegisteredList.clear()
        lastRegisteredList.addAll(generated)

        generated.forEach { item ->
            upsertOutputEntry(page2Output, item)
        }
    }

    fun updateCatalogItemPrice(itemId: String, newPrice: Double) {
        val safePrice = if (newPrice < 0.0) 0.0 else newPrice
        val idx = excelItems.indexOfFirst { it.id == itemId }
        if (idx >= 0) {
            val updated = excelItems[idx].copy(price = safePrice)
            excelItems[idx] = updated

            // همگام‌سازی قیمت در اقلام تنظیم‌شده ترانس‌ها و آرایش‌های خط
            transformerConfigs.values.forEach { list ->
                for (i in list.indices) {
                    if (list[i].itemName.equals(updated.itemName, ignoreCase = true)) {
                        list[i] = list[i].copy(unitPrice = safePrice)
                    }
                }
            }
            lineConfigs.values.forEach { list ->
                for (i in list.indices) {
                    if (list[i].itemName.equals(updated.itemName, ignoreCase = true)) {
                        list[i] = list[i].copy(unitPrice = safePrice)
                    }
                }
            }
            statusBanner = "قیمت «${updated.itemName}» به ${formatToman(safePrice)} تومان تغییر یافت."
        }
    }

    fun addExtraManualItemToCalculation(
        name: String,
        code: String,
        unit: String,
        qty: Double,
        price: Double
    ) {
        if (name.isBlank()) return
        val entry = OutputEntry(
            id = UUID.randomUUID().toString(),
            section = "اقلام اضافی",
            subLabel = "دستی",
            itemCode = code.ifBlank { "-" },
            itemName = name.trim(),
            unit = unit.ifBlank { "عدد" },
            qty = if (qty <= 0.0) 1.0 else qty,
            unitPrice = if (price < 0.0) 0.0 else price,
            isExtraManual = true
        )
        upsertOutputEntry(page2Output, entry)
        lastRegisteredTitle = "لیست ثبت‌شده: اقلام اضافی"
        lastRegisteredList.clear()
        lastRegisteredList.add(entry)
        statusBanner = "قلم اضافی «${entry.itemName}» به محاسبه کلی و خروجی اضافه شد."
    }

    fun adjustQty(list: MutableList<OutputEntry>, id: String, delta: Double) {
        val idx = list.indexOfFirst { it.id == id }
        if (idx >= 0) {
            val item = list[idx]
            val next = item.qty + delta
            if (next <= 0.0) {
                list.removeAt(idx)
            } else {
                list[idx] = item.copy(qty = next)
            }
        }
    }

    val pickExcelLauncher = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.GetContent()
    ) { uri: Uri? ->
        if (uri != null) {
            parseFourColumnExcel(context, uri)
                .onSuccess { parsed ->
                    excelItems.clear()
                    excelItems.addAll(parsed)
                    excelFileName = uri.lastPathSegment ?: "list.xlsx"

                    when (importTarget) {
                        ExcelImportTarget.ALL_TRANSFORMERS -> {
                            transformerTypes.forEach { tName ->
                                transformerConfigs[tName] = mutableStateListOf<ConfiguredGroupItem>().apply {
                                    addAll(parsed.map { row ->
                                        ConfiguredGroupItem(
                                            itemCode = row.itemCode,
                                            itemName = row.itemName,
                                            qty = row.qty,
                                            unit = row.unit,
                                            unitPrice = row.price
                                        )
                                    })
                                }
                            }
                            statusBanner = "اکسل ۴ ستونه (${parsed.size} قلم) برای همه ${transformerTypes.size} ترانس تنظیم شد."
                        }

                        ExcelImportTarget.SINGLE_TRANSFORMER -> {
                            transformerConfigs[activeSingleTransformerTarget] =
                                mutableStateListOf<ConfiguredGroupItem>().apply {
                                    addAll(parsed.map { row ->
                                        ConfiguredGroupItem(
                                            itemCode = row.itemCode,
                                            itemName = row.itemName,
                                            qty = row.qty,
                                            unit = row.unit,
                                            unitPrice = row.price
                                        )
                                    })
                                }
                            statusBanner = "اکسل ۴ ستونه (${parsed.size} قلم) برای «$activeSingleTransformerTarget» تنظیم شد."
                        }

                        ExcelImportTarget.LINE_ARRANGEMENT -> {
                            lineConfigs[activeLineTarget] =
                                mutableStateListOf<ConfiguredGroupItem>().apply {
                                    addAll(parsed.map { row ->
                                        ConfiguredGroupItem(
                                            itemCode = row.itemCode,
                                            itemName = row.itemName,
                                            qty = row.qty,
                                            unit = row.unit,
                                            unitPrice = row.price
                                        )
                                    })
                                }
                            statusBanner = "اکسل ۴ ستونه (${parsed.size} قلم) برای آرایش خط «$activeLineTarget» تنظیم شد."
                        }

                        ExcelImportTarget.NONE -> {
                            statusBanner = "فایل اکسل ۴ ستونه با ${parsed.size} قلم بارگذاری شد."
                        }
                    }
                    importTarget = ExcelImportTarget.NONE
                }
                .onFailure { err ->
                    importTarget = ExcelImportTarget.NONE
                    statusBanner = "خطا در خواندن اکسل: ${err.message}"
                }
        } else {
            importTarget = ExcelImportTarget.NONE
        }
    }

    val grandTotalAll = page2Output.sumOf { it.totalPrice }
    val grandTotalTransformers = page3TransOutput.sumOf { it.totalPrice }

    Scaffold(
        containerColor = MaterialTheme.colorScheme.background,
        topBar = {
            val title = when (currentPage) {
                0 -> "صفحه ۱: ترانس، آرایش خط و اقلام"
                1 -> "صفحه ۲: خروجی و محاسبه کلی"
                2 -> "صفحه ۳: خروجی ترانس"
                else -> "صفحه ۴: تنظیمات، اکسل و اقلام اضافی"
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
                0 -> Page1OverviewView(
                    transOpen = transOpen,
                    onToggleTrans = { transOpen = !transOpen },
                    lineOpen = lineOpen,
                    onToggleLine = { lineOpen = !lineOpen },
                    extraOpen = extraOpen,
                    onToggleExtra = { extraOpen = !extraOpen },
                    transformerTypes = transformerTypes,
                    lineTypes = lineTypes,
                    statusBanner = statusBanner,
                    lastRegisteredTitle = lastRegisteredTitle,
                    lastRegisteredList = lastRegisteredList,
                    onPickTransformer = { applyTransformerToOutput(it, 1.0) },
                    onPickLine = { applyLineToOutput(it, 1.0) },
                    onGoToPage4 = { currentPage = 3 }
                )

                1 -> Page2OutputTableView(
                    title = "محاسبه کلی (ترانس، آرایش خط و اقلام اضافی)",
                    items = page2Output,
                    grandTotal = grandTotalAll,
                    onAdjustQty = { id, d -> adjustQty(page2Output, id, d) },
                    onRemove = { id -> page2Output.removeAll { it.id == id } },
                    onClear = { page2Output.clear() }
                )

                2 -> Page2OutputTableView(
                    title = "خروجی اختصاصی ترانس‌ها",
                    items = page3TransOutput,
                    grandTotal = grandTotalTransformers,
                    onAdjustQty = { id, d -> adjustQty(page3TransOutput, id, d) },
                    onRemove = { id -> page3TransOutput.removeAll { it.id == id } },
                    onClear = { page3TransOutput.clear() }
                )

                3 -> Page4FullSetupView(
                    excelFileName = excelFileName,
                    statusBanner = statusBanner,
                    grandTotalAll = grandTotalAll,
                    excelItems = excelItems,
                    transformerTypes = transformerTypes,
                    lineTypes = lineTypes,
                    transformerConfigs = transformerConfigs,
                    lineConfigs = lineConfigs,
                    lastRegisteredTitle = lastRegisteredTitle,
                    lastRegisteredList = lastRegisteredList,
                    onLaunchExcelImport = { target, singleTrans, lineTarget ->
                        importTarget = target
                        activeSingleTransformerTarget = singleTrans
                        activeLineTarget = lineTarget
                        pickExcelLauncher.launch(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    },
                    onUpdateCatalogPrice = { id, newPrice ->
                        updateCatalogItemPrice(id, newPrice)
                    },
                    onAddLineType = { newLine ->
                        val clean = newLine.trim()
                        if (clean.isNotEmpty() && !lineTypes.contains(clean)) {
                            lineTypes.add(clean)
                            statusBanner = "آرایش خط «$clean» اضافه شد."
                        }
                    },
                    onSaveTransformerItem = { tType, cfg ->
                        saveItemToMap(transformerConfigs, tType, cfg)
                        statusBanner = "قلم «${cfg.itemName}» (${formatQty(cfg.qty)}) برای $tType ثبت شد."
                    },
                    onRemoveTransformerItem = { tType, itemId ->
                        transformerConfigs[tType]?.removeAll { it.id == itemId }
                    },
                    onRegisterTransformerNow = { tType, mult ->
                        applyTransformerToOutput(tType, mult)
                    },
                    onSaveLineItem = { lType, cfg ->
                        saveItemToMap(lineConfigs, lType, cfg)
                        statusBanner = "قلم «${cfg.itemName}» (${formatQty(cfg.qty)}) برای آرایش خط $lType ثبت شد."
                    },
                    onRemoveLineItem = { lType, itemId ->
                        lineConfigs[lType]?.removeAll { it.id == itemId }
                    },
                    onRegisterLineNow = { lType, mult ->
                        applyLineToOutput(lType, mult)
                    },
                    onAddManualExtraItem = { name, code, unit, qty, price ->
                        addExtraManualItemToCalculation(name, code, unit, qty, price)
                    }
                )
            }
        }
    }
}

@Composable
private fun Page1OverviewView(
    transOpen: Boolean,
    onToggleTrans: () -> Unit,
    lineOpen: Boolean,
    onToggleLine: () -> Unit,
    extraOpen: Boolean,
    onToggleExtra: () -> Unit,
    transformerTypes: List<String>,
    lineTypes: List<String>,
    statusBanner: String?,
    lastRegisteredTitle: String?,
    lastRegisteredList: List<OutputEntry>,
    onPickTransformer: (String) -> Unit,
    onPickLine: (String) -> Unit,
    onGoToPage4: () -> Unit
) {
    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        if (statusBanner != null) {
            item {
                Card(
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondaryContainer),
                    border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary)
                ) {
                    Text(
                        text = statusBanner,
                        modifier = Modifier.padding(12.dp),
                        color = MaterialTheme.colorScheme.onSecondaryContainer
                    )
                }
            }
        }

        if (lastRegisteredTitle != null && lastRegisteredList.isNotEmpty()) {
            item {
                RegisteredItemsSummaryCard(
                    title = lastRegisteredTitle,
                    entries = lastRegisteredList
                )
            }
        }

        item {
            ExpandableGroupCard(
                title = "ترانس‌ها",
                expanded = transOpen,
                onToggle = onToggleTrans,
                options = transformerTypes,
                onOptionClick = onPickTransformer
            )
        }

        item {
            ExpandableGroupCard(
                title = "آرایش خط",
                expanded = lineOpen,
                onToggle = onToggleLine,
                options = lineTypes,
                onOptionClick = onPickLine
            )
        }

        item {
            Card(
                modifier = Modifier.fillMaxWidth(),
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary)
            ) {
                Column(
                    modifier = Modifier
                        .fillMaxWidth()
                        .clickable(onClick = onToggleExtra)
                        .padding(16.dp),
                    verticalArrangement = Arrangement.spacedBy(8.dp)
                ) {
                    Row(
                        modifier = Modifier.fillMaxWidth(),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Text(
                            "اقلام اضافی و تنظیمات اکسل",
                            style = MaterialTheme.typography.titleMedium,
                            fontWeight = FontWeight.Bold,
                            color = MaterialTheme.colorScheme.primary
                        )
                        Icon(
                            imageVector = if (extraOpen) Icons.Default.ExpandLess else Icons.Default.ExpandMore,
                            contentDescription = null,
                            tint = MaterialTheme.colorScheme.primary
                        )
                    }
                    AnimatedVisibility(visible = extraOpen) {
                        Button(
                            onClick = onGoToPage4,
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.secondary,
                                contentColor = MaterialTheme.colorScheme.onSecondary
                            )
                        ) {
                            Text("ورود به صفحه ۴ برای تنظیم و ثبت اقلام", fontWeight = FontWeight.Bold)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun RegisteredItemsSummaryCard(
    title: String,
    entries: List<OutputEntry>
) {
    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = Color.White),
        border = BorderStroke(1.5.dp, MaterialTheme.colorScheme.secondary)
    ) {
        Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(6.dp)) {
            Text(
                text = "$title (${entries.size} قلم)",
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.primary
            )
            entries.forEachIndexed { i, item ->
                Text(
                    text = "${i + 1}. [${item.itemCode}] ${item.itemName} — تعداد: ${formatQty(item.qty)} ${item.unit} | فی: ${formatToman(item.unitPrice)} | جمع: ${formatToman(item.totalPrice)}",
                    style = MaterialTheme.typography.bodySmall,
                    color = OnBlueContainer
                )
            }
        }
    }
}

@Composable
private fun ExpandableGroupCard(
    title: String,
    expanded: Boolean,
    onToggle: () -> Unit,
    options: List<String>,
    onOptionClick: (String) -> Unit
) {
    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
        border = BorderStroke(
            width = if (expanded) 2.dp else 1.dp,
            color = if (expanded) MaterialTheme.colorScheme.secondary else MaterialTheme.colorScheme.primary.copy(alpha = 0.25f)
        )
    ) {
        Column(modifier = Modifier.fillMaxWidth()) {
            Row(
                modifier = Modifier
                    .fillMaxWidth()
                    .clickable(onClick = onToggle)
                    .padding(16.dp),
                horizontalArrangement = Arrangement.SpaceBetween,
                verticalAlignment = Alignment.CenterVertically
            ) {
                Text(
                    title,
                    style = MaterialTheme.typography.titleMedium,
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.primary
                )
                Icon(
                    imageVector = if (expanded) Icons.Default.ExpandLess else Icons.Default.ExpandMore,
                    contentDescription = null,
                    tint = MaterialTheme.colorScheme.primary
                )
            }

            AnimatedVisibility(visible = expanded) {
                Column(
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(start = 16.dp, end = 16.dp, bottom = 16.dp),
                    verticalArrangement = Arrangement.spacedBy(8.dp)
                ) {
                    options.forEach { opt ->
                        OutlinedButton(
                            onClick = { onOptionClick(opt) },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.outlinedButtonColors(
                                containerColor = MaterialTheme.colorScheme.secondaryContainer,
                                contentColor = MaterialTheme.colorScheme.onSecondaryContainer
                            ),
                            border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary)
                        ) {
                            Text(opt, fontWeight = FontWeight.SemiBold)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun RtlCell(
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
            .height(44.dp)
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
private fun Page2OutputTableView(
    title: String,
    items: List<OutputEntry>,
    grandTotal: Double,
    onAdjustQty: (String, Double) -> Unit,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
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
            Text(title, fontWeight = FontWeight.Bold, color = MaterialTheme.colorScheme.primary)
            if (items.isNotEmpty()) {
                TextButton(onClick = onClear) { Text("پاک کردن") }
            }
        }

        Card(
            colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
            modifier = Modifier.fillMaxWidth()
        ) {
            Text(
                text = "جمع کل محاسبه‌شده: ${formatToman(grandTotal)} تومان",
                modifier = Modifier.padding(12.dp),
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.onSecondary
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
                        RtlCell("ردیف", 48.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("بخش / زیرگروه", 130.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("کد کالا", 95.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("نام کالا", 185.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("تعداد (- / +)", 150.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("واحد", 70.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("قیمت", 105.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("جمع ردیف", 115.dp, GridHeaderBg, Color.White, bold = true)
                        RtlCell("حذف", 55.dp, GridHeaderBg, Color.White, bold = true)
                    }
                }

                itemsIndexed(items, key = { _, it -> it.id }) { idx, entry ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    Row(verticalAlignment = Alignment.CenterVertically) {
                        RtlCell((idx + 1).toString(), 48.dp, BlueContainer, OnBlueContainer, bold = true)
                        RtlCell("${entry.section} (${entry.subLabel})", 130.dp, bg, OnBlueContainer)
                        RtlCell(entry.itemCode, 95.dp, bg, OnBlueContainer)
                        RtlCell(entry.itemName, 185.dp, bg, OnBlueContainer, bold = true)

                        Row(
                            modifier = Modifier
                                .width(150.dp)
                                .height(44.dp)
                                .background(YellowContainer)
                                .border(0.7.dp, GridBorderColor)
                                .padding(horizontal = 4.dp),
                            horizontalArrangement = Arrangement.SpaceBetween,
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            IconButton(
                                onClick = { onAdjustQty(entry.id, -1.0) },
                                modifier = Modifier.size(30.dp)
                            ) {
                                Icon(Icons.Default.Remove, contentDescription = "کم کردن", tint = BluePrimary)
                            }
                            Text(
                                text = formatQty(entry.qty),
                                fontWeight = FontWeight.Bold,
                                color = OnYellowContainer,
                                style = MaterialTheme.typography.bodyMedium
                            )
                            IconButton(
                                onClick = { onAdjustQty(entry.id, 1.0) },
                                modifier = Modifier.size(30.dp)
                            ) {
                                Icon(Icons.Default.Add, contentDescription = "اضافه کردن", tint = BluePrimary)
                            }
                        }

                        RtlCell(entry.unit, 70.dp, bg, OnBlueContainer)
                        RtlCell(formatToman(entry.unitPrice), 105.dp, bg, OnBlueContainer)
                        RtlCell(formatToman(entry.totalPrice), 115.dp, bg, BluePrimary, bold = true)

                        Box(
                            modifier = Modifier
                                .width(55.dp)
                                .height(44.dp)
                                .background(bg)
                                .border(0.7.dp, GridBorderColor),
                            contentAlignment = Alignment.Center
                        ) {
                            IconButton(
                                onClick = { onRemove(entry.id) },
                                modifier = Modifier.size(32.dp)
                            ) {
                                Icon(Icons.Default.Delete, contentDescription = "حذف", tint = BluePrimary)
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page4FullSetupView(
    excelFileName: String,
    statusBanner: String?,
    grandTotalAll: Double,
    excelItems: List<CatalogItemRow>,
    transformerTypes: List<String>,
    lineTypes: List<String>,
    transformerConfigs: Map<String, MutableList<ConfiguredGroupItem>>,
    lineConfigs: Map<String, MutableList<ConfiguredGroupItem>>,
    lastRegisteredTitle: String?,
    lastRegisteredList: List<OutputEntry>,
    onLaunchExcelImport: (target: ExcelImportTarget, singleTrans: String, lineTarget: String) -> Unit,
    onUpdateCatalogPrice: (itemId: String, newPrice: Double) -> Unit,
    onAddLineType: (String) -> Unit,
    onSaveTransformerItem: (String, ConfiguredGroupItem) -> Unit,
    onRemoveTransformerItem: (String, String) -> Unit,
    onRegisterTransformerNow: (String, Double) -> Unit,
    onSaveLineItem: (String, ConfiguredGroupItem) -> Unit,
    onRemoveLineItem: (String, String) -> Unit,
    onRegisterLineNow: (String, Double) -> Unit,
    onAddManualExtraItem: (name: String, code: String, unit: String, qty: Double, price: Double) -> Unit
) {
    var activeTab by remember { mutableIntStateOf(0) } // 0: ترانس‌ها، 1: آرایش خط، 2: اقلام اضافی، 3: جدول اکسل و قیمت‌ها
    val excelHScroll = rememberScrollState()

    // دیالوگ تغییر قیمت قلم پس از وارد کردن اکسل
    var editingPriceItem by remember { mutableStateOf<CatalogItemRow?>(null) }
    var editedPriceInput by remember { mutableStateOf("") }

    // وضعیت فرم تنظیم ترانس
    var selectedTrans by remember { mutableStateOf(transformerTypes.first()) }
    var transMenuOpen by remember { mutableStateOf(false) }
    var transExcelMenuOpen by remember { mutableStateOf(false) }
    var transItemCode by remember { mutableStateOf("") }
    var transItemName by remember { mutableStateOf("") }
    var transItemQty by remember { mutableStateOf("1") }
    var transItemPrice by remember { mutableStateOf("0") }
    var transRunCount by remember { mutableStateOf("1") }

    // وضعیت فرم تنظیم آرایش خط
    var selectedLine by remember(lineTypes) {
        mutableStateOf(lineTypes.firstOrNull() ?: "1F")
    }
    var newLineName by remember { mutableStateOf("") }
    var lineMenuOpen by remember { mutableStateOf(false) }
    var lineExcelMenuOpen by remember { mutableStateOf(false) }
    var lineItemCode by remember { mutableStateOf("") }
    var lineItemName by remember { mutableStateOf("") }
    var lineItemQty by remember { mutableStateOf("1") }
    var lineItemPrice by remember { mutableStateOf("0") }
    var lineRunCount by remember { mutableStateOf("1") }

    // وضعیت فرم اقلام اضافی خارج از اکسل برای محاسبه کلی
    var extraName by remember { mutableStateOf("") }
    var extraCode by remember { mutableStateOf("") }
    var extraQty by remember { mutableStateOf("1") }
    var extraPrice by remember { mutableStateOf("") }

    if (editingPriceItem != null) {
        val targetRow = editingPriceItem!!
        AlertDialog(
            onDismissRequest = { editingPriceItem = null },
            title = { Text("تغییر قیمت: ${targetRow.itemName}", fontWeight = FontWeight.Bold) },
            text = {
                OutlinedTextField(
                    value = editedPriceInput,
                    onValueChange = { editedPriceInput = it },
                    label = { Text("قیمت جدید (تومان)") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                    singleLine = true
                )
            },
            confirmButton = {
                Button(
                    onClick = {
                        onUpdateCatalogPrice(targetRow.id, parseCleanPrice(editedPriceInput))
                        editingPriceItem = null
                    },
                    colors = ButtonDefaults.buttonColors(
                        containerColor = MaterialTheme.colorScheme.primary,
                        contentColor = MaterialTheme.colorScheme.onPrimary
                    )
                ) {
                    Text("ذخیره قیمت")
                }
            },
            dismissButton = {
                TextButton(onClick = { editingPriceItem = null }) {
                    Text("انصراف")
                }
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
                        .padding(12.dp),
                    horizontalArrangement = Arrangement.SpaceBetween,
                    verticalAlignment = Alignment.CenterVertically
                ) {
                    Text(
                        text = "جمع کل: ${formatToman(grandTotalAll)} تومان",
                        fontWeight = FontWeight.Bold,
                        color = MaterialTheme.colorScheme.onSecondary
                    )
                    Button(
                        onClick = {
                            onLaunchExcelImport(ExcelImportTarget.NONE, selectedTrans, selectedLine)
                        },
                        colors = ButtonDefaults.buttonColors(
                            containerColor = MaterialTheme.colorScheme.primary,
                            contentColor = MaterialTheme.colorScheme.onPrimary
                        )
                    ) {
                        Icon(Icons.Default.UploadFile, contentDescription = null, modifier = Modifier.size(18.dp))
                        Spacer(modifier = Modifier.width(6.dp))
                        Text("انتخاب اکسل ۴ ستونه", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }

        item {
            Text(
                text = "فایل: $excelFileName (${excelItems.size} ردیف)",
                style = MaterialTheme.typography.bodySmall,
                color = MaterialTheme.colorScheme.primary,
                fontWeight = FontWeight.SemiBold
            )
            if (statusBanner != null) {
                Text(
                    text = statusBanner,
                    style = MaterialTheme.typography.bodySmall,
                    color = OnYellowContainer,
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(top = 4.dp)
                        .background(YellowContainer)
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
                val tabs = listOf("تنظیم ترانس", "آرایش خط", "اقلام اضافی", "جدول اکسل و قیمت")
                tabs.forEachIndexed { index, label ->
                    FilterChip(
                        selected = activeTab == index,
                        onClick = { activeTab = index },
                        label = { Text(label, fontWeight = FontWeight.Bold) },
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
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                    border = BorderStroke(1.dp, MaterialTheme.colorScheme.primary)
                ) {
                    Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(8.dp)) {
                        Text("تنظیم و ثبت اقلام ترانس‌ها (بدون افزودن نوع ترانس جدید)", fontWeight = FontWeight.Bold, color = MaterialTheme.colorScheme.primary)

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedButton(
                                onClick = {
                                    onLaunchExcelImport(ExcelImportTarget.ALL_TRANSFORMERS, selectedTrans, selectedLine)
                                },
                                modifier = Modifier.weight(1f),
                                colors = ButtonDefaults.outlinedButtonColors(
                                    containerColor = YellowContainer,
                                    contentColor = OnYellowContainer
                                )
                            ) {
                                Text("اکسل برای همه ترانس‌ها", maxLines = 1, overflow = TextOverflow.Ellipsis, fontWeight = FontWeight.Bold)
                            }
                            OutlinedButton(
                                onClick = {
                                    onLaunchExcelImport(ExcelImportTarget.SINGLE_TRANSFORMER, selectedTrans, selectedLine)
                                },
                                modifier = Modifier.weight(1f),
                                colors = ButtonDefaults.outlinedButtonColors(
                                    containerColor = Color.White,
                                    contentColor = MaterialTheme.colorScheme.primary
                                )
                            ) {
                                Text("اکسل برای $selectedTrans", maxLines = 1, overflow = TextOverflow.Ellipsis, fontWeight = FontWeight.Bold)
                            }
                        }

                        Row(
                            modifier = Modifier.fillMaxWidth(),
                            horizontalArrangement = Arrangement.spacedBy(8.dp),
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Box(modifier = Modifier.weight(1f)) {
                                OutlinedButton(
                                    onClick = { transMenuOpen = true },
                                    modifier = Modifier.fillMaxWidth(),
                                    colors = ButtonDefaults.outlinedButtonColors(
                                        containerColor = Color.White,
                                        contentColor = MaterialTheme.colorScheme.primary
                                    )
                                ) {
                                    Text("ترانس: $selectedTrans", maxLines = 1, overflow = TextOverflow.Ellipsis)
                                }
                                DropdownMenu(expanded = transMenuOpen, onDismissRequest = { transMenuOpen = false }) {
                                    transformerTypes.forEach { t ->
                                        DropdownMenuItem(
                                            text = { Text(t) },
                                            onClick = {
                                                selectedTrans = t
                                                transMenuOpen = false
                                            }
                                        )
                                    }
                                }
                            }

                            Box(modifier = Modifier.weight(1f)) {
                                OutlinedButton(
                                    onClick = { transExcelMenuOpen = true },
                                    modifier = Modifier.fillMaxWidth(),
                                    colors = ButtonDefaults.outlinedButtonColors(
                                        containerColor = YellowContainer,
                                        contentColor = OnYellowContainer
                                    )
                                ) {
                                    Text("انتخاب قلم از اکسل", maxLines = 1, overflow = TextOverflow.Ellipsis)
                                }
                                DropdownMenu(expanded = transExcelMenuOpen, onDismissRequest = { transExcelMenuOpen = false }) {
                                    excelItems.forEach { row ->
                                        DropdownMenuItem(
                                            text = { Text("${row.itemName} (تعداد: ${formatQty(row.qty)})") },
                                            onClick = {
                                                transItemCode = row.itemCode
                                                transItemName = row.itemName
                                                transItemQty = formatQty(row.qty)
                                                transItemPrice = row.price.toLong().toString()
                                                transExcelMenuOpen = false
                                            }
                                        )
                                    }
                                }
                            }
                        }

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedTextField(
                                value = transItemName,
                                onValueChange = { transItemName = it },
                                label = { Text("نام کالا") },
                                singleLine = true,
                                modifier = Modifier.weight(1.5f)
                            )
                            OutlinedTextField(
                                value = transItemQty,
                                onValueChange = { transItemQty = it },
                                label = { Text("تعداد") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                                singleLine = true,
                                modifier = Modifier.weight(0.8f)
                            )
                        }

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedTextField(
                                value = transItemCode,
                                onValueChange = { transItemCode = it },
                                label = { Text("کد کالا") },
                                singleLine = true,
                                modifier = Modifier.weight(1f)
                            )
                            OutlinedTextField(
                                value = transItemPrice,
                                onValueChange = { transItemPrice = it },
                                label = { Text("قیمت (تومان)") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                                singleLine = true,
                                modifier = Modifier.weight(1f)
                            )
                        }

                        Button(
                            onClick = {
                                if (transItemName.isNotBlank()) {
                                    onSaveTransformerItem(
                                        selectedTrans,
                                        ConfiguredGroupItem(
                                            itemCode = transItemCode.ifBlank { "-" },
                                            itemName = transItemName.trim(),
                                            qty = parseCleanDouble(transItemQty, 1.0),
                                            unitPrice = parseCleanPrice(transItemPrice)
                                        )
                                    )
                                    transItemName = ""
                                    transItemCode = ""
                                    transItemQty = "1"
                                }
                            },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.primary,
                                contentColor = MaterialTheme.colorScheme.onPrimary
                            )
                        ) {
                            Icon(Icons.Default.CheckCircle, contentDescription = null)
                            Spacer(modifier = Modifier.width(6.dp))
                            Text("ثبت قلم در ترانس انتخاب‌شده", fontWeight = FontWeight.Bold)
                        }

                        val currentTransItems = transformerConfigs[selectedTrans].orEmpty()
                        currentTransItems.forEach { cfg ->
                            Card(colors = CardDefaults.cardColors(containerColor = Color.White)) {
                                Row(
                                    modifier = Modifier
                                        .fillMaxWidth()
                                        .padding(horizontal = 10.dp, vertical = 6.dp),
                                    horizontalArrangement = Arrangement.SpaceBetween,
                                    verticalAlignment = Alignment.CenterVertically
                                ) {
                                    Text(
                                        text = "${cfg.itemName} | تعداد: ${formatQty(cfg.qty)} | فی: ${formatToman(cfg.unitPrice)}",
                                        style = MaterialTheme.typography.bodySmall,
                                        modifier = Modifier.weight(1f)
                                    )
                                    IconButton(
                                        onClick = { onRemoveTransformerItem(selectedTrans, cfg.id) },
                                        modifier = Modifier.size(28.dp)
                                    ) {
                                        Icon(Icons.Default.Delete, contentDescription = null, tint = BluePrimary)
                                    }
                                }
                            }
                        }

                        Row(
                            modifier = Modifier.fillMaxWidth(),
                            horizontalArrangement = Arrangement.spacedBy(8.dp),
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            OutlinedTextField(
                                value = transRunCount,
                                onValueChange = { transRunCount = it },
                                label = { Text("تعداد ثبت") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                                singleLine = true,
                                modifier = Modifier.width(105.dp)
                            )
                            Button(
                                onClick = {
                                    onRegisterTransformerNow(selectedTrans, parseCleanDouble(transRunCount, 1.0))
                                },
                                modifier = Modifier.weight(1f),
                                colors = ButtonDefaults.buttonColors(
                                    containerColor = MaterialTheme.colorScheme.secondary,
                                    contentColor = MaterialTheme.colorScheme.onSecondary
                                )
                            ) {
                                Text("ثبت و نمایش لیست ترانس", fontWeight = FontWeight.Bold)
                            }
                        }
                    }
                }
            }
        }

        if (activeTab == 1) {
            item {
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
                    border = BorderStroke(1.dp, MaterialTheme.colorScheme.primary)
                ) {
                    Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(8.dp)) {
                        Text("تنظیم، اضافه کردن و ثبت آرایش خط", fontWeight = FontWeight.Bold, color = MaterialTheme.colorScheme.primary)

                        Row(
                            modifier = Modifier.fillMaxWidth(),
                            horizontalArrangement = Arrangement.spacedBy(8.dp),
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            OutlinedTextField(
                                value = newLineName,
                                onValueChange = { newLineName = it },
                                label = { Text("آرایش خط جدید (مثلاً 3F-2)") },
                                singleLine = true,
                                modifier = Modifier.weight(1f)
                            )
                            Button(
                                onClick = {
                                    if (newLineName.isNotBlank()) {
                                        onAddLineType(newLineName)
                                        selectedLine = newLineName.trim()
                                        newLineName = ""
                                    }
                                },
                                colors = ButtonDefaults.buttonColors(
                                    containerColor = MaterialTheme.colorScheme.secondary,
                                    contentColor = MaterialTheme.colorScheme.onSecondary
                                )
                            ) {
                                Icon(Icons.Default.Add, contentDescription = null, modifier = Modifier.size(18.dp))
                                Spacer(modifier = Modifier.width(4.dp))
                                Text("اضافه کردن آرایش")
                            }
                        }

                        OutlinedButton(
                            onClick = {
                                onLaunchExcelImport(ExcelImportTarget.LINE_ARRANGEMENT, selectedTrans, selectedLine)
                            },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.outlinedButtonColors(
                                containerColor = YellowContainer,
                                contentColor = OnYellowContainer
                            )
                        ) {
                            Text("وارد کردن اکسل ۴ ستونه برای آرایش خط «$selectedLine»", fontWeight = FontWeight.Bold)
                        }

                        Row(
                            modifier = Modifier.fillMaxWidth(),
                            horizontalArrangement = Arrangement.spacedBy(8.dp),
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Box(modifier = Modifier.weight(1f)) {
                                OutlinedButton(
                                    onClick = { lineMenuOpen = true },
                                    modifier = Modifier.fillMaxWidth(),
                                    colors = ButtonDefaults.outlinedButtonColors(
                                        containerColor = Color.White,
                                        contentColor = MaterialTheme.colorScheme.primary
                                    )
                                ) {
                                    Text("آرایش: $selectedLine", maxLines = 1, overflow = TextOverflow.Ellipsis)
                                }
                                DropdownMenu(expanded = lineMenuOpen, onDismissRequest = { lineMenuOpen = false }) {
                                    lineTypes.forEach { l ->
                                        DropdownMenuItem(
                                            text = { Text(l) },
                                            onClick = {
                                                selectedLine = l
                                                lineMenuOpen = false
                                            }
                                        )
                                    }
                                }
                            }

                            Box(modifier = Modifier.weight(1f)) {
                                OutlinedButton(
                                    onClick = { lineExcelMenuOpen = true },
                                    modifier = Modifier.fillMaxWidth(),
                                    colors = ButtonDefaults.outlinedButtonColors(
                                        containerColor = YellowContainer,
                                        contentColor = OnYellowContainer
                                    )
                                ) {
                                    Text("انتخاب قلم از اکسل", maxLines = 1, overflow = TextOverflow.Ellipsis)
                                }
                                DropdownMenu(expanded = lineExcelMenuOpen, onDismissRequest = { lineExcelMenuOpen = false }) {
                                    excelItems.forEach { row ->
                                        DropdownMenuItem(
                                            text = { Text("${row.itemName} (تعداد: ${formatQty(row.qty)})") },
                                            onClick = {
                                                lineItemCode = row.itemCode
                                                lineItemName = row.itemName
                                                lineItemQty = formatQty(row.qty)
                                                lineItemPrice = row.price.toLong().toString()
                                                lineExcelMenuOpen = false
                                            }
                                        )
                                    }
                                }
                            }
                        }

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedTextField(
                                value = lineItemName,
                                onValueChange = { lineItemName = it },
                                label = { Text("نام قلم خط") },
                                singleLine = true,
                                modifier = Modifier.weight(1.5f)
                            )
                            OutlinedTextField(
                                value = lineItemQty,
                                onValueChange = { lineItemQty = it },
                                label = { Text("تعداد") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                                singleLine = true,
                                modifier = Modifier.weight(0.8f)
                            )
                        }

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedTextField(
                                value = lineItemCode,
                                onValueChange = { lineItemCode = it },
                                label = { Text("کد کالا") },
                                singleLine = true,
                                modifier = Modifier.weight(1f)
                            )
                            OutlinedTextField(
                                value = lineItemPrice,
                                onValueChange = { lineItemPrice = it },
                                label = { Text("قیمت (تومان)") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                                singleLine = true,
                                modifier = Modifier.weight(1f)
                            )
                        }

                        Button(
                            onClick = {
                                if (lineItemName.isNotBlank()) {
                                    onSaveLineItem(
                                        selectedLine,
                                        ConfiguredGroupItem(
                                            itemCode = lineItemCode.ifBlank { "-" },
                                            itemName = lineItemName.trim(),
                                            qty = parseCleanDouble(lineItemQty, 1.0),
                                            unitPrice = parseCleanPrice(lineItemPrice)
                                        )
                                    )
                                    lineItemName = ""
                                    lineItemCode = ""
                                    lineItemQty = "1"
                                }
                            },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.primary,
                                contentColor = MaterialTheme.colorScheme.onPrimary
                            )
                        ) {
                            Icon(Icons.Default.CheckCircle, contentDescription = null)
                            Spacer(modifier = Modifier.width(6.dp))
                            Text("ثبت قلم برای آرایش خط", fontWeight = FontWeight.Bold)
                        }

                        val currentLineItems = lineConfigs[selectedLine].orEmpty()
                        currentLineItems.forEach { cfg ->
                            Card(colors = CardDefaults.cardColors(containerColor = Color.White)) {
                                Row(
                                    modifier = Modifier
                                        .fillMaxWidth()
                                        .padding(horizontal = 10.dp, vertical = 6.dp),
                                    horizontalArrangement = Arrangement.SpaceBetween,
                                    verticalAlignment = Alignment.CenterVertically
                                ) {
                                    Text(
                                        text = "${cfg.itemName} | تعداد: ${formatQty(cfg.qty)} | فی: ${formatToman(cfg.unitPrice)}",
                                        style = MaterialTheme.typography.bodySmall,
                                        modifier = Modifier.weight(1f)
                                    )
                                    IconButton(
                                        onClick = { onRemoveLineItem(selectedLine, cfg.id) },
                                        modifier = Modifier.size(28.dp)
                                    ) {
                                        Icon(Icons.Default.Delete, contentDescription = null, tint = BluePrimary)
                                    }
                                }
                            }
                        }

                        Row(
                            modifier = Modifier.fillMaxWidth(),
                            horizontalArrangement = Arrangement.spacedBy(8.dp),
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            OutlinedTextField(
                                value = lineRunCount,
                                onValueChange = { lineRunCount = it },
                                label = { Text("ضریب/تعداد") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                                singleLine = true,
                                modifier = Modifier.width(105.dp)
                            )
                            Button(
                                onClick = {
                                    onRegisterLineNow(selectedLine, parseCleanDouble(lineRunCount, 1.0))
                                },
                                modifier = Modifier.weight(1f),
                                colors = ButtonDefaults.buttonColors(
                                    containerColor = MaterialTheme.colorScheme.secondary,
                                    contentColor = MaterialTheme.colorScheme.onSecondary
                                )
                            ) {
                                Text("ثبت و نمایش لیست آرایش", fontWeight = FontWeight.Bold)
                            }
                        }
                    }
                }
            }
        }

        if (activeTab == 2) {
            item {
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondaryContainer),
                    border = BorderStroke(1.5.dp, MaterialTheme.colorScheme.secondary)
                ) {
                    Column(modifier = Modifier.padding(12.dp), verticalArrangement = Arrangement.spacedBy(8.dp)) {
                        Text(
                            "اقلام اضافی (خارج از اکسل) و ورود به محاسبه کلی",
                            fontWeight = FontWeight.Bold,
                            color = MaterialTheme.colorScheme.onSecondaryContainer
                        )

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedTextField(
                                value = extraName,
                                onValueChange = { extraName = it },
                                label = { Text("نام قلم اضافی") },
                                singleLine = true,
                                modifier = Modifier.weight(1.5f)
                            )
                            OutlinedTextField(
                                value = extraCode,
                                onValueChange = { extraCode = it },
                                label = { Text("کد (اختیاری)") },
                                singleLine = true,
                                modifier = Modifier.weight(0.8f)
                            )
                        }

                        Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                            OutlinedTextField(
                                value = extraQty,
                                onValueChange = { extraQty = it },
                                label = { Text("تعداد") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                                singleLine = true,
                                modifier = Modifier.weight(0.8f)
                            )
                            OutlinedTextField(
                                value = extraPrice,
                                onValueChange = { extraPrice = it },
                                label = { Text("قیمت (تومان)") },
                                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                                singleLine = true,
                                modifier = Modifier.weight(1.2f)
                            )
                        }

                        Button(
                            onClick = {
                                if (extraName.isNotBlank()) {
                                    onAddManualExtraItem(
                                        extraName,
                                        extraCode,
                                        "عدد",
                                        parseCleanDouble(extraQty, 1.0),
                                        parseCleanPrice(extraPrice)
                                    )
                                    extraName = ""
                                    extraCode = ""
                                    extraQty = "1"
                                    extraPrice = ""
                                }
                            },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.buttonColors(
                                containerColor = MaterialTheme.colorScheme.primary,
                                contentColor = MaterialTheme.colorScheme.onPrimary
                            )
                        ) {
                            Icon(Icons.Default.Add, contentDescription = null)
                            Spacer(modifier = Modifier.width(6.dp))
                            Text("افزودن به محاسبه کلی", fontWeight = FontWeight.Bold)
                        }
                    }
                }
            }
        }

        if (activeTab == 3) {
            item {
                Text(
                    "جدول اکسل راست‌به‌چپ (برای تغییر قیمت هر قلم روی دکمه ویرایش یا قیمت بزنید):",
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.primary
                )
                Spacer(modifier = Modifier.height(6.dp))

                Box(
                    modifier = Modifier
                        .fillMaxWidth()
                        .height(340.dp)
                        .border(1.dp, MaterialTheme.colorScheme.primary)
                        .background(Color.White)
                        .horizontalScroll(excelHScroll)
                ) {
                    LazyColumn {
                        item {
                            Row {
                                RtlCell("ردیف", 65.dp, GridHeaderBg, Color.White, bold = true)
                                RtlCell("کد کالا", 105.dp, GridHeaderBg, Color.White, bold = true)
                                RtlCell("نام کالا", 195.dp, GridHeaderBg, Color.White, bold = true)
                                RtlCell("تعداد", 85.dp, GridHeaderBg, Color.White, bold = true)
                                RtlCell("قیمت (تومان)", 125.dp, GridHeaderBg, Color.White, bold = true)
                                RtlCell("تغییر قیمت", 95.dp, GridHeaderBg, Color.White, bold = true)
                            }
                        }

                        itemsIndexed(excelItems, key = { _, it -> it.id }) { idx, row ->
                            val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                            val openEditor: () -> Unit = {
                                editingPriceItem = row
                                editedPriceInput = row.price.toLong().toString()
                            }
                            Row(verticalAlignment = Alignment.CenterVertically) {
                                RtlCell(row.rowNumber, 65.dp, BlueContainer, OnBlueContainer, bold = true)
                                RtlCell(row.itemCode, 105.dp, bg, OnBlueContainer)
                                RtlCell(row.itemName, 195.dp, bg, OnBlueContainer, bold = true)
                                RtlCell(formatQty(row.qty), 85.dp, bg, OnBlueContainer)
                                RtlCell(
                                    text = formatToman(row.price),
                                    width = 125.dp,
                                    bgColor = YellowContainer,
                                    textColor = OnYellowContainer,
                                    bold = true,
                                    onClick = openEditor
                                )
                                Box(
                                    modifier = Modifier
                                        .width(95.dp)
                                        .height(44.dp)
                                        .background(bg)
                                        .border(0.7.dp, GridBorderColor),
                                    contentAlignment = Alignment.Center
                                ) {
                                    IconButton(
                                        onClick = openEditor,
                                        modifier = Modifier.size(32.dp)
                                    ) {
                                        Icon(Icons.Default.Edit, contentDescription = "تغییر قیمت", tint = BluePrimary)
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        // نمایش لیست ثبت‌شده بلافاصله پس از ثبت ترانس، آرایش خط یا اقلام اضافی
        if (lastRegisteredTitle != null && lastRegisteredList.isNotEmpty()) {
            item {
                RegisteredItemsSummaryCard(
                    title = lastRegisteredTitle,
                    entries = lastRegisteredList
                )
            }
        }
    }
}
