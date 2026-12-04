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
import androidx.compose.material.icons.filled.ExpandLess
import androidx.compose.material.icons.filled.ExpandMore
import androidx.compose.material.icons.filled.Outbox
import androidx.compose.material.icons.filled.Remove
import androidx.compose.material.icons.filled.UploadFile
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
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateListOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.Dp
import androidx.compose.ui.unit.dp
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.Sheet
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

data class TransformerMaterialRow(
    val rowNumber: String,
    val itemCode: String,
    val itemName: String,
    val unit: String,
    val unitPrice: Double,
    val quantitiesByTransformer: Map<String, Double>
)

data class SimpleGroupMaterialRow(
    val groupKey: String,
    val itemCode: String,
    val itemName: String,
    val unit: String,
    val unitPrice: Double,
    val qty: Double
)

data class LoadedWorkbookCatalog(
    val transformerHeaders: List<String>,
    val transformerRows: List<TransformerMaterialRow>,
    val lineHeaders: List<String>,
    val lineRows: List<SimpleGroupMaterialRow>,
    val extraHeaders: List<String>,
    val extraRows: List<SimpleGroupMaterialRow>
)

data class OutputItemEntry(
    val id: String,
    val section: String,
    val subLabel: String,
    val itemCode: String,
    val itemName: String,
    val unit: String,
    val qty: Double,
    val unitPrice: Double
) {
    val totalPrice: Double get() = qty * unitPrice
}

private object WorkbookDefaults {
    val transformerHeaders: List<String> = listOf(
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

    val lineOptions: List<String> = listOf("1F", "2F", "3F", "T")
    val extraOnlyOptions: List<String> = listOf("کنتور", "جرقه گیر", "برق گیر")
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

private fun parseSimpleGroupSheet(
    sheet: Sheet?,
    formatter: DataFormatter,
    defaultGroupName: String
): List<SimpleGroupMaterialRow> {
    if (sheet == null) return emptyList()
    val rows = mutableListOf<SimpleGroupMaterialRow>()
    for (r in 1..sheet.lastRowNum) {
        val row = sheet.getRow(r) ?: continue
        val groupKey = formatter.formatCellValue(row.getCell(0)).trim().ifEmpty { defaultGroupName }
        val code = formatter.formatCellValue(row.getCell(1)).trim().ifEmpty { "-" }
        val name = formatter.formatCellValue(row.getCell(2)).trim().ifEmpty { groupKey }
        val unit = formatter.formatCellValue(row.getCell(3)).trim().ifEmpty { "عدد" }
        val price = parseCleanPrice(formatter.formatCellValue(row.getCell(4)))
        val qty = parseCleanDouble(formatter.formatCellValue(row.getCell(5)), 1.0)

        if (groupKey.isEmpty() && name.isEmpty()) continue
        rows.add(
            SimpleGroupMaterialRow(
                groupKey = groupKey,
                itemCode = code,
                itemName = name,
                unit = unit,
                unitPrice = price,
                qty = qty
            )
        )
    }
    return rows
}

private fun parseWorkbookCatalog(context: Context, uri: Uri): Result<LoadedWorkbookCatalog> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("امکان باز کردن فایل اکسل وجود ندارد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val formatter = DataFormatter()

                val invoiceSheet = wb.getSheet("فاکتور فروش") ?: wb.getSheetAt(0)
                val headerRow = invoiceSheet.getRow(0)
                    ?: error("ردیف سرستون در شیت ترانس یافت نشد.")

                val transformerCols = mutableListOf<Pair<Int, String>>()
                for (c in 5 until headerRow.lastCellNum) {
                    val headerText = formatter.formatCellValue(headerRow.getCell(c)).trim()
                    if (headerText.isNotEmpty()) {
                        transformerCols.add(c to headerText)
                    }
                }

                val parsedTransformers = mutableListOf<TransformerMaterialRow>()
                for (r in 1..invoiceSheet.lastRowNum) {
                    val row = invoiceSheet.getRow(r) ?: continue
                    val rowNum = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val name = formatter.formatCellValue(row.getCell(2)).trim()
                    val unit = formatter.formatCellValue(row.getCell(3)).trim().ifEmpty { "عدد" }
                    val unitPrice = parseCleanPrice(formatter.formatCellValue(row.getCell(4)))

                    if (name.isEmpty() && code.isEmpty()) continue

                    val qtyMap = linkedMapOf<String, Double>()
                    for ((colIndex, tName) in transformerCols) {
                        val qtyVal = parseCleanDouble(
                            formatter.formatCellValue(row.getCell(colIndex)),
                            0.0
                        )
                        qtyMap[tName] = qtyVal
                    }

                    parsedTransformers.add(
                        TransformerMaterialRow(
                            rowNumber = rowNum.ifEmpty { r.toString() },
                            itemCode = code,
                            itemName = name,
                            unit = unit,
                            unitPrice = unitPrice,
                            quantitiesByTransformer = qtyMap
                        )
                    )
                }

                val lineSheet = wb.getSheet("خط") ?: wb.getSheet("Line")
                val parsedLines = parseSimpleGroupSheet(lineSheet, formatter, "خط")
                val extractedLineHeaders = parsedLines.map { it.groupKey }.distinct()
                    .ifEmpty { WorkbookDefaults.lineOptions }

                val extraSheet = wb.getSheet("اقلام فقط") ?: wb.getSheet("Extra")
                val parsedExtras = parseSimpleGroupSheet(extraSheet, formatter, "اقلام فقط")
                val extractedExtraHeaders = parsedExtras.map { it.groupKey }.distinct()
                    .ifEmpty { WorkbookDefaults.extraOnlyOptions }

                LoadedWorkbookCatalog(
                    transformerHeaders = transformerCols.map { it.second }.ifEmpty { WorkbookDefaults.transformerHeaders },
                    transformerRows = parsedTransformers,
                    lineHeaders = extractedLineHeaders,
                    lineRows = parsedLines,
                    extraHeaders = extractedExtraHeaders,
                    extraRows = parsedExtras
                )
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
            MaterialTheme(colorScheme = BlueYellowColorScheme) {
                GridMaterialsApp()
            }
        }
    }
}

@OptIn(ExperimentalMaterial3Api::class)
@Composable
fun GridMaterialsApp() {
    val context = LocalContext.current

    var currentPage by remember { mutableIntStateOf(0) }

    var transOpen by remember { mutableStateOf(true) }
    var lineOpen by remember { mutableStateOf(false) }
    var onlyItemsOpen by remember { mutableStateOf(false) }

    var transformerHeaders by remember { mutableStateOf(WorkbookDefaults.transformerHeaders) }
    var transformerRows by remember { mutableStateOf<List<TransformerMaterialRow>>(emptyList()) }

    var lineHeaders by remember { mutableStateOf(WorkbookDefaults.lineOptions) }
    var lineRows by remember { mutableStateOf<List<SimpleGroupMaterialRow>>(emptyList()) }

    var extraHeaders by remember { mutableStateOf(WorkbookDefaults.extraOnlyOptions) }
    var extraRows by remember { mutableStateOf<List<SimpleGroupMaterialRow>>(emptyList()) }

    var excelSourceLabel by remember { mutableStateOf("هنوز فایل list.xlsx انتخاب نشده است") }
    var excelStatus by remember { mutableStateOf<String?>(null) }

    val page2CombinedOutput = remember { mutableStateListOf<OutputItemEntry>() }
    val page3TransOutput = remember { mutableStateListOf<OutputItemEntry>() }

    val pickExcelLauncher = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.GetContent()
    ) { uri: Uri? ->
        if (uri != null) {
            parseWorkbookCatalog(context, uri)
                .onSuccess { loaded ->
                    transformerHeaders = loaded.transformerHeaders
                    transformerRows = loaded.transformerRows
                    lineHeaders = loaded.lineHeaders
                    lineRows = loaded.lineRows
                    extraHeaders = loaded.extraHeaders
                    extraRows = loaded.extraRows
                    excelSourceLabel = uri.lastPathSegment ?: "list.xlsx"
                    excelStatus =
                        "ترانس: ${loaded.transformerRows.size} قلم | خط: ${loaded.lineRows.size} قلم | اقلام فقط: ${loaded.extraRows.size} قلم"
                }
                .onFailure { err ->
                    excelStatus = "خطا در خواندن فایل: ${err.message}"
                }
        }
    }

    fun upsertToList(targetList: MutableList<OutputItemEntry>, incoming: OutputItemEntry) {
        val existingIdx = targetList.indexOfFirst {
            it.itemName == incoming.itemName &&
                it.section == incoming.section &&
                it.subLabel == incoming.subLabel
        }
        if (existingIdx >= 0) {
            val current = targetList[existingIdx]
            targetList[existingIdx] = current.copy(qty = current.qty + incoming.qty)
        } else {
            targetList.add(incoming)
        }
    }

    fun registerTransformerToOutput(transformerName: String, multiplier: Double = 1.0) {
        val safeMult = if (multiplier <= 0.0) 1.0 else multiplier
        val matchingItems = transformerRows.mapNotNull { row ->
            val qty = row.quantitiesByTransformer[transformerName] ?: 0.0
            if (qty > 0.0) {
                OutputItemEntry(
                    id = UUID.randomUUID().toString(),
                    section = "ترانس",
                    subLabel = transformerName,
                    itemCode = row.itemCode,
                    itemName = row.itemName,
                    unit = row.unit,
                    qty = qty * safeMult,
                    unitPrice = row.unitPrice
                )
            } else {
                null
            }
        }

        if (matchingItems.isNotEmpty()) {
            matchingItems.forEach { entry ->
                upsertToList(page2CombinedOutput, entry)
                upsertToList(
                    page3TransOutput,
                    entry.copy(id = UUID.randomUUID().toString())
                )
            }
            excelStatus = "ثبت شد: $transformerName (${formatQty(safeMult)} دستگاه) -> ${matchingItems.size} قلم"
        } else {
            val fallback = OutputItemEntry(
                id = UUID.randomUUID().toString(),
                section = "ترانس",
                subLabel = transformerName,
                itemCode = "-",
                itemName = transformerName,
                unit = "دستگاه",
                qty = safeMult,
                unitPrice = 0.0
            )
            upsertToList(page2CombinedOutput, fallback)
            upsertToList(page3TransOutput, fallback.copy(id = UUID.randomUUID().toString()))
            excelStatus = if (transformerRows.isEmpty()) {
                "فایلی بارگذاری نشده؛ $transformerName به صورت پیش‌فرض ثبت شد."
            } else {
                "برای $transformerName در اکسل مقداری ثبت نشده بود؛ به صورت پیش‌فرض ثبت شد."
            }
        }
    }

    fun addGroupSelection(sectionName: String, label: String, rowsSource: List<SimpleGroupMaterialRow>) {
        val matched = rowsSource.filter {
            it.groupKey.equals(label, ignoreCase = true) ||
                it.itemName.equals(label, ignoreCase = true)
        }
        if (matched.isNotEmpty()) {
            matched.forEach { item ->
                upsertToList(
                    page2CombinedOutput,
                    OutputItemEntry(
                        id = UUID.randomUUID().toString(),
                        section = sectionName,
                        subLabel = label,
                        itemCode = item.itemCode,
                        itemName = item.itemName,
                        unit = item.unit,
                        qty = item.qty,
                        unitPrice = item.unitPrice
                    )
                )
            }
            excelStatus = "$sectionName ($label): ${matched.size} قلم به خروجی اضافه شد."
        } else {
            upsertToList(
                page2CombinedOutput,
                OutputItemEntry(
                    id = UUID.randomUUID().toString(),
                    section = sectionName,
                    subLabel = label,
                    itemCode = "-",
                    itemName = label,
                    unit = "عدد",
                    qty = 1.0,
                    unitPrice = 0.0
                )
            )
            excelStatus = "$sectionName ($label) به خروجی صفحه ۲ اضافه شد."
        }
    }

    fun adjustItemQty(list: MutableList<OutputItemEntry>, itemId: String, delta: Double) {
        val idx = list.indexOfFirst { it.id == itemId }
        if (idx >= 0) {
            val item = list[idx]
            val nextQty = item.qty + delta
            if (nextQty <= 0.0) {
                list.removeAt(idx)
            } else {
                list[idx] = item.copy(qty = nextQty)
            }
        }
    }

    fun addCustomItemToOutput(
        targetList: MutableList<OutputItemEntry>,
        section: String,
        subLabel: String,
        code: String,
        name: String,
        unit: String,
        qty: Double,
        price: Double
    ) {
        if (name.isBlank()) return
        upsertToList(
            targetList,
            OutputItemEntry(
                id = UUID.randomUUID().toString(),
                section = section,
                subLabel = subLabel.ifBlank { section },
                itemCode = code.ifBlank { "-" },
                itemName = name.trim(),
                unit = unit.ifBlank { "عدد" },
                qty = if (qty <= 0.0) 1.0 else qty,
                unitPrice = if (price < 0.0) 0.0 else price
            )
        )
    }

    Scaffold(
        containerColor = MaterialTheme.colorScheme.background,
        topBar = {
            val title = when (currentPage) {
                0 -> "صفحه ۱: ترانس، خط و اقلام فقط"
                1 -> "صفحه ۲: خروجی ترانس، خط و اقلام"
                2 -> "صفحه ۳: خروجی ترانس"
                else -> "صفحه ۴: لیست اقلام و اکسل"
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
                0 -> Page1Sections(
                    transOpen = transOpen,
                    onToggleTrans = { transOpen = !transOpen },
                    lineOpen = lineOpen,
                    onToggleLine = { lineOpen = !lineOpen },
                    onlyItemsOpen = onlyItemsOpen,
                    onToggleOnlyItems = { onlyItemsOpen = !onlyItemsOpen },
                    transformerHeaders = transformerHeaders,
                    lineHeaders = lineHeaders,
                    extraHeaders = extraHeaders,
                    statusMessage = excelStatus,
                    onSelectTransformer = { registerTransformerToOutput(it, 1.0) },
                    onSelectLine = { addGroupSelection("خط", it, lineRows) },
                    onSelectExtraItem = { addGroupSelection("اقلام فقط", it, extraRows) }
                )

                1 -> Page2CombinedExcelOutput(
                    items = page2CombinedOutput,
                    transformerHeaders = transformerHeaders,
                    catalogItems = transformerRows,
                    onRegisterTransformer = { tName, count ->
                        registerTransformerToOutput(tName, count)
                    },
                    onAdjustQty = { id, delta ->
                        adjustItemQty(page2CombinedOutput, id, delta)
                    },
                    onAddCustomItem = { sec, sub, code, name, unit, qty, price ->
                        addCustomItemToOutput(
                            page2CombinedOutput,
                            sec,
                            sub,
                            code,
                            name,
                            unit,
                            qty,
                            price
                        )
                        if (sec == "ترانس") {
                            addCustomItemToOutput(
                                page3TransOutput,
                                sec,
                                sub,
                                code,
                                name,
                                unit,
                                qty,
                                price
                            )
                        }
                    },
                    onRemove = { id -> page2CombinedOutput.removeAll { it.id == id } },
                    onClear = { page2CombinedOutput.clear() }
                )

                2 -> Page3TransformerExcelOutput(
                    items = page3TransOutput,
                    transformerHeaders = transformerHeaders,
                    catalogItems = transformerRows,
                    onRegisterTransformer = { tName, count ->
                        registerTransformerToOutput(tName, count)
                    },
                    onAdjustQty = { id, delta ->
                        adjustItemQty(page3TransOutput, id, delta)
                    },
                    onAddCustomTransItem = { tName, code, name, unit, qty, price ->
                        addCustomItemToOutput(
                            page3TransOutput,
                            "ترانس",
                            tName,
                            code,
                            name,
                            unit,
                            qty,
                            price
                        )
                        addCustomItemToOutput(
                            page2CombinedOutput,
                            "ترانس",
                            tName,
                            code,
                            name,
                            unit,
                            qty,
                            price
                        )
                    },
                    onRemove = { id -> page3TransOutput.removeAll { it.id == id } },
                    onClear = { page3TransOutput.clear() }
                )

                3 -> Page4ExcelInput(
                    sourceLabel = excelSourceLabel,
                    statusMessage = excelStatus,
                    transformerHeaders = transformerHeaders,
                    transformerRows = transformerRows,
                    lineRows = lineRows,
                    extraRows = extraRows,
                    onPickFile = {
                        pickExcelLauncher.launch(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    }
                )
            }
        }
    }
}

@Composable
private fun Page1Sections(
    transOpen: Boolean,
    onToggleTrans: () -> Unit,
    lineOpen: Boolean,
    onToggleLine: () -> Unit,
    onlyItemsOpen: Boolean,
    onToggleOnlyItems: () -> Unit,
    transformerHeaders: List<String>,
    lineHeaders: List<String>,
    extraHeaders: List<String>,
    statusMessage: String?,
    onSelectTransformer: (String) -> Unit,
    onSelectLine: (String) -> Unit,
    onSelectExtraItem: (String) -> Unit
) {
    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        if (statusMessage != null) {
            item {
                Card(
                    colors = CardDefaults.cardColors(
                        containerColor = MaterialTheme.colorScheme.secondaryContainer
                    ),
                    border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary)
                ) {
                    Text(
                        text = statusMessage,
                        modifier = Modifier.padding(12.dp),
                        color = MaterialTheme.colorScheme.onSecondaryContainer,
                        style = MaterialTheme.typography.bodyMedium
                    )
                }
            }
        }

        item {
            SectionExpandableCard(
                title = "ترانس",
                expanded = transOpen,
                onToggle = onToggleTrans,
                options = transformerHeaders,
                onOptionClick = onSelectTransformer
            )
        }

        item {
            SectionExpandableCard(
                title = "خط",
                expanded = lineOpen,
                onToggle = onToggleLine,
                options = lineHeaders,
                onOptionClick = onSelectLine
            )
        }

        item {
            SectionExpandableCard(
                title = "اقلام فقط",
                expanded = onlyItemsOpen,
                onToggle = onToggleOnlyItems,
                options = extraHeaders,
                onOptionClick = onSelectExtraItem
            )
        }
    }
}

@Composable
private fun SectionExpandableCard(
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
                    options.forEach { option ->
                        OutlinedButton(
                            onClick = { onOptionClick(option) },
                            modifier = Modifier.fillMaxWidth(),
                            colors = ButtonDefaults.outlinedButtonColors(
                                containerColor = MaterialTheme.colorScheme.secondaryContainer,
                                contentColor = MaterialTheme.colorScheme.onSecondaryContainer
                            ),
                            border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary)
                        ) {
                            Text(option, fontWeight = FontWeight.SemiBold)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun TransformerRegisterBox(
    transformerHeaders: List<String>,
    onRegister: (String, Double) -> Unit
) {
    var selectedTrans by remember(transformerHeaders) {
        mutableStateOf(transformerHeaders.firstOrNull() ?: "ترانس 10")
    }
    var deviceCountText by remember { mutableStateOf("1") }
    var menuExpanded by remember { mutableStateOf(false) }

    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant),
        border = BorderStroke(1.5.dp, MaterialTheme.colorScheme.primary)
    ) {
        Column(
            modifier = Modifier.padding(12.dp),
            verticalArrangement = Arrangement.spacedBy(8.dp)
        ) {
            Text(
                text = "ثبت ترانس در خروجی",
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.primary
            )
            Row(
                modifier = Modifier.fillMaxWidth(),
                horizontalArrangement = Arrangement.spacedBy(8.dp),
                verticalAlignment = Alignment.CenterVertically
            ) {
                Box(modifier = Modifier.weight(1.4f)) {
                    OutlinedButton(
                        onClick = { menuExpanded = true },
                        modifier = Modifier.fillMaxWidth(),
                        colors = ButtonDefaults.outlinedButtonColors(
                            containerColor = Color.White,
                            contentColor = MaterialTheme.colorScheme.primary
                        )
                    ) {
                        Text(selectedTrans, maxLines = 1, overflow = TextOverflow.Ellipsis)
                    }
                    DropdownMenu(
                        expanded = menuExpanded,
                        onDismissRequest = { menuExpanded = false }
                    ) {
                        transformerHeaders.forEach { tName ->
                            DropdownMenuItem(
                                text = { Text(tName) },
                                onClick = {
                                    selectedTrans = tName
                                    menuExpanded = false
                                }
                            )
                        }
                    }
                }

                OutlinedTextField(
                    value = deviceCountText,
                    onValueChange = { deviceCountText = it },
                    label = { Text("تعداد ترانس") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                    singleLine = true,
                    modifier = Modifier.weight(0.9f)
                )

                Button(
                    onClick = {
                        val cnt = parseCleanDouble(deviceCountText, 1.0)
                        onRegister(selectedTrans, cnt)
                    },
                    colors = ButtonDefaults.buttonColors(
                        containerColor = MaterialTheme.colorScheme.secondary,
                        contentColor = MaterialTheme.colorScheme.onSecondary
                    )
                ) {
                    Icon(Icons.Default.CheckCircle, contentDescription = null, modifier = Modifier.size(18.dp))
                    Spacer(modifier = Modifier.width(4.dp))
                    Text("ثبت ترانس", fontWeight = FontWeight.Bold)
                }
            }
        }
    }
}

@Composable
private fun AddItemToOutputBox(
    defaultSection: String,
    defaultSubLabel: String,
    catalogItems: List<TransformerMaterialRow>,
    onAddItem: (section: String, subLabel: String, code: String, name: String, unit: String, qty: Double, price: Double) -> Unit
) {
    var selectedSection by remember { mutableStateOf(defaultSection) }
    var subLabelText by remember { mutableStateOf(defaultSubLabel) }
    var codeText by remember { mutableStateOf("") }
    var nameText by remember { mutableStateOf("") }
    var unitText by remember { mutableStateOf("عدد") }
    var qtyText by remember { mutableStateOf("1") }
    var priceText by remember { mutableStateOf("0") }
    var catalogMenuOpen by remember { mutableStateOf(false) }

    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondaryContainer),
        border = BorderStroke(1.dp, MaterialTheme.colorScheme.secondary)
    ) {
        Column(
            modifier = Modifier.padding(12.dp),
            verticalArrangement = Arrangement.spacedBy(8.dp)
        ) {
            Row(
                modifier = Modifier.fillMaxWidth(),
                horizontalArrangement = Arrangement.SpaceBetween,
                verticalAlignment = Alignment.CenterVertically
            ) {
                Text(
                    text = "افزودن قلم به خروجی",
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.onSecondaryContainer
                )
                if (catalogItems.isNotEmpty()) {
                    Box {
                        TextButton(onClick = { catalogMenuOpen = true }) {
                            Text("انتخاب از اکسل", fontWeight = FontWeight.Bold)
                        }
                        DropdownMenu(
                            expanded = catalogMenuOpen,
                            onDismissRequest = { catalogMenuOpen = false }
                        ) {
                            catalogItems.take(25).forEach { row ->
                                DropdownMenuItem(
                                    text = { Text("${row.itemName} (${row.unit})") },
                                    onClick = {
                                        codeText = row.itemCode
                                        nameText = row.itemName
                                        unitText = row.unit
                                        priceText = row.unitPrice.toLong().toString()
                                        catalogMenuOpen = false
                                    }
                                )
                            }
                        }
                    }
                }
            }

            if (defaultSection == "ترانس") {
                Row(horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                    listOf("ترانس", "خط", "اقلام فقط").forEach { sec ->
                        FilterChip(
                            selected = selectedSection == sec,
                            onClick = {
                                selectedSection = sec
                                subLabelText = sec
                            },
                            label = { Text(sec) },
                            colors = FilterChipDefaults.filterChipColors(
                                selectedContainerColor = MaterialTheme.colorScheme.primary,
                                selectedLabelColor = MaterialTheme.colorScheme.onPrimary
                            )
                        )
                    }
                }
            }

            Row(
                modifier = Modifier.fillMaxWidth(),
                horizontalArrangement = Arrangement.spacedBy(8.dp)
            ) {
                OutlinedTextField(
                    value = nameText,
                    onValueChange = { nameText = it },
                    label = { Text("نام قلم") },
                    singleLine = true,
                    modifier = Modifier.weight(1.6f)
                )
                OutlinedTextField(
                    value = codeText,
                    onValueChange = { codeText = it },
                    label = { Text("کد") },
                    singleLine = true,
                    modifier = Modifier.weight(0.9f)
                )
            }

            Row(
                modifier = Modifier.fillMaxWidth(),
                horizontalArrangement = Arrangement.spacedBy(8.dp),
                verticalAlignment = Alignment.CenterVertically
            ) {
                OutlinedTextField(
                    value = qtyText,
                    onValueChange = { qtyText = it },
                    label = { Text("مقدار") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
                    singleLine = true,
                    modifier = Modifier.weight(0.8f)
                )
                OutlinedTextField(
                    value = unitText,
                    onValueChange = { unitText = it },
                    label = { Text("واحد") },
                    singleLine = true,
                    modifier = Modifier.weight(0.75f)
                )
                OutlinedTextField(
                    value = priceText,
                    onValueChange = { priceText = it },
                    label = { Text("فی (تومان)") },
                    keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number),
                    singleLine = true,
                    modifier = Modifier.weight(1.05f)
                )
            }

            Button(
                onClick = {
                    if (nameText.isNotBlank()) {
                        onAddItem(
                            selectedSection,
                            subLabelText,
                            codeText,
                            nameText,
                            unitText,
                            parseCleanDouble(qtyText, 1.0),
                            parseCleanPrice(priceText)
                        )
                        nameText = ""
                        codeText = ""
                        qtyText = "1"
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
                Text("افزودن قلم به خروجی", fontWeight = FontWeight.Bold)
            }
        }
    }
}

@Composable
private fun ExcelSheetCell(
    text: String,
    width: Dp,
    bgColor: Color,
    textColor: Color,
    bold: Boolean = false
) {
    Box(
        modifier = Modifier
            .width(width)
            .height(44.dp)
            .background(bgColor)
            .border(0.7.dp, GridBorderColor)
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
private fun OutputExcelTable(
    items: List<OutputItemEntry>,
    onAdjustQty: (String, Double) -> Unit,
    onRemove: (String) -> Unit,
    modifier: Modifier = Modifier
) {
    val hScroll = rememberScrollState()

    Box(
        modifier = modifier
            .fillMaxWidth()
            .border(1.dp, MaterialTheme.colorScheme.primary)
            .background(Color.White)
            .horizontalScroll(hScroll)
    ) {
        LazyColumn {
            item {
                Row {
                    ExcelSheetCell("#", 42.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("بخش / ترانس", 125.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("شرح کالا", 180.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("تعداد / کم و زیاد", 150.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("واحد", 70.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("قیمت واحد", 105.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("جمع کل", 115.dp, GridHeaderBg, Color.White, bold = true)
                    ExcelSheetCell("حذف", 55.dp, GridHeaderBg, Color.White, bold = true)
                }
            }

            itemsIndexed(items, key = { _, it -> it.id }) { index, entry ->
                val rowBg = if (index % 2 == 0) Color.White else GridStripeBg
                Row(verticalAlignment = Alignment.CenterVertically) {
                    ExcelSheetCell(
                        text = (index + 1).toString(),
                        width = 42.dp,
                        bgColor = BlueContainer,
                        textColor = OnBlueContainer,
                        bold = true
                    )
                    ExcelSheetCell(
                        text = "${entry.section} (${entry.subLabel})",
                        width = 125.dp,
                        bgColor = rowBg,
                        textColor = OnBlueContainer
                    )
                    ExcelSheetCell(
                        text = entry.itemName,
                        width = 180.dp,
                        bgColor = rowBg,
                        textColor = OnBlueContainer,
                        bold = true
                    )

                    // سلول اکسل با دکمه‌های منفی (-) و مثبت (+)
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
                            Icon(
                                imageVector = Icons.Default.Remove,
                                contentDescription = "کم کردن",
                                tint = BluePrimary,
                                modifier = Modifier.size(18.dp)
                            )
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
                            Icon(
                                imageVector = Icons.Default.Add,
                                contentDescription = "اضافه کردن",
                                tint = BluePrimary,
                                modifier = Modifier.size(18.dp)
                            )
                        }
                    }

                    ExcelSheetCell(
                        text = entry.unit,
                        width = 70.dp,
                        bgColor = rowBg,
                        textColor = OnBlueContainer
                    )
                    ExcelSheetCell(
                        text = formatToman(entry.unitPrice),
                        width = 105.dp,
                        bgColor = rowBg,
                        textColor = OnBlueContainer
                    )
                    ExcelSheetCell(
                        text = formatToman(entry.totalPrice),
                        width = 115.dp,
                        bgColor = rowBg,
                        textColor = BluePrimary,
                        bold = true
                    )

                    Box(
                        modifier = Modifier
                            .width(55.dp)
                            .height(44.dp)
                            .background(rowBg)
                            .border(0.7.dp, GridBorderColor),
                        contentAlignment = Alignment.Center
                    ) {
                        IconButton(
                            onClick = { onRemove(entry.id) },
                            modifier = Modifier.size(32.dp)
                        ) {
                            Icon(
                                imageVector = Icons.Default.Delete,
                                contentDescription = "حذف ردیف",
                                tint = BluePrimary,
                                modifier = Modifier.size(18.dp)
                            )
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page2CombinedExcelOutput(
    items: List<OutputItemEntry>,
    transformerHeaders: List<String>,
    catalogItems: List<TransformerMaterialRow>,
    onRegisterTransformer: (String, Double) -> Unit,
    onAdjustQty: (String, Double) -> Unit,
    onAddCustomItem: (String, String, String, String, String, Double, Double) -> Unit,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
) {
    val grandTotal = items.sumOf { it.totalPrice }
    var showForms by remember { mutableStateOf(true) }

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(8.dp)
    ) {
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.SpaceBetween,
            verticalAlignment = Alignment.CenterVertically
        ) {
            Text(
                text = "جدول خروجی اکسل (${items.size} قلم)",
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.primary
            )
            Row {
                TextButton(onClick = { showForms = !showForms }) {
                    Text(if (showForms) "مخفی کردن فرم‌ها" else "نمایش فرم‌ها")
                }
                if (items.isNotEmpty()) {
                    TextButton(onClick = onClear) { Text("پاک کردن") }
                }
            }
        }

        if (showForms) {
            TransformerRegisterBox(
                transformerHeaders = transformerHeaders,
                onRegister = onRegisterTransformer
            )
            AddItemToOutputBox(
                defaultSection = "ترانس",
                defaultSubLabel = "دستی",
                catalogItems = catalogItems,
                onAddItem = onAddCustomItem
            )
        }

        Card(
            colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
            modifier = Modifier.fillMaxWidth()
        ) {
            Text(
                text = "جمع کل خروجی: ${formatToman(grandTotal)} تومان",
                modifier = Modifier.padding(10.dp),
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.onSecondary
            )
        }

        OutputExcelTable(
            items = items,
            onAdjustQty = onAdjustQty,
            onRemove = onRemove,
            modifier = Modifier.weight(1f)
        )
    }
}

@Composable
private fun Page3TransformerExcelOutput(
    items: List<OutputItemEntry>,
    transformerHeaders: List<String>,
    catalogItems: List<TransformerMaterialRow>,
    onRegisterTransformer: (String, Double) -> Unit,
    onAdjustQty: (String, Double) -> Unit,
    onAddCustomTransItem: (String, String, String, String, Double, Double) -> Unit,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
) {
    val grandTotal = items.sumOf { it.totalPrice }
    var showForms by remember { mutableStateOf(true) }

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(8.dp)
    ) {
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.SpaceBetween,
            verticalAlignment = Alignment.CenterVertically
        ) {
            Text(
                text = "جدول خروجی ترانس (${items.size} قلم)",
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.primary
            )
            Row {
                TextButton(onClick = { showForms = !showForms }) {
                    Text(if (showForms) "مخفی کردن فرم‌ها" else "نمایش فرم‌ها")
                }
                if (items.isNotEmpty()) {
                    TextButton(onClick = onClear) { Text("پاک کردن") }
                }
            }
        }

        if (showForms) {
            TransformerRegisterBox(
                transformerHeaders = transformerHeaders,
                onRegister = onRegisterTransformer
            )
            AddItemToOutputBox(
                defaultSection = "ترانس",
                defaultSubLabel = transformerHeaders.firstOrNull() ?: "ترانس",
                catalogItems = catalogItems,
                onAddItem = { _, sub, code, name, unit, qty, price ->
                    onAddCustomTransItem(sub, code, name, unit, qty, price)
                }
            )
        }

        Card(
            colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
            modifier = Modifier.fillMaxWidth()
        ) {
            Text(
                text = "جمع کل ترانس‌ها: ${formatToman(grandTotal)} تومان",
                modifier = Modifier.padding(10.dp),
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.onSecondary
            )
        }

        OutputExcelTable(
            items = items,
            onAdjustQty = onAdjustQty,
            onRemove = onRemove,
            modifier = Modifier.weight(1f)
        )
    }
}

@Composable
private fun Page4ExcelInput(
    sourceLabel: String,
    statusMessage: String?,
    transformerHeaders: List<String>,
    transformerRows: List<TransformerMaterialRow>,
    lineRows: List<SimpleGroupMaterialRow>,
    extraRows: List<SimpleGroupMaterialRow>,
    onPickFile: () -> Unit
) {
    val hScroll = rememberScrollState()

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(8.dp)
    ) {
        Button(
            onClick = onPickFile,
            modifier = Modifier.fillMaxWidth(),
            colors = ButtonDefaults.buttonColors(
                containerColor = MaterialTheme.colorScheme.secondary,
                contentColor = MaterialTheme.colorScheme.onSecondary
            )
        ) {
            Icon(Icons.Default.UploadFile, contentDescription = null)
            Spacer(modifier = Modifier.width(8.dp))
            Text("انتخاب فایل اکسل (list.xlsx)", fontWeight = FontWeight.Bold)
        }

        Text("فایل انتخاب‌شده: $sourceLabel", color = MaterialTheme.colorScheme.primary, fontWeight = FontWeight.SemiBold)

        if (statusMessage != null) {
            Text(statusMessage, color = MaterialTheme.colorScheme.primary, style = MaterialTheme.typography.bodySmall)
        }

        // نمایش ماتریس واقعی اکسل (ستون‌های ۱ تا ۵ + ستون‌های ترانس)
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
                        ExcelSheetCell("ردیف", 55.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelSheetCell("کد کالا", 95.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelSheetCell("شرح کالا", 180.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelSheetCell("واحد", 70.dp, GridHeaderBg, Color.White, bold = true)
                        ExcelSheetCell("قیمت واحد", 105.dp, GridHeaderBg, Color.White, bold = true)
                        transformerHeaders.forEach { tCol ->
                            ExcelSheetCell(tCol, 90.dp, GridHeaderBg, Color.White, bold = true)
                        }
                    }
                }

                itemsIndexed(transformerRows) { idx, row ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    Row {
                        ExcelSheetCell(row.rowNumber, 55.dp, BlueContainer, OnBlueContainer, bold = true)
                        ExcelSheetCell(row.itemCode, 95.dp, bg, OnBlueContainer)
                        ExcelSheetCell(row.itemName, 180.dp, bg, OnBlueContainer, bold = true)
                        ExcelSheetCell(row.unit, 70.dp, bg, OnBlueContainer)
                        ExcelSheetCell(formatToman(row.unitPrice), 105.dp, bg, OnBlueContainer)
                        transformerHeaders.forEach { tCol ->
                            val q = row.quantitiesByTransformer[tCol] ?: 0.0
                            ExcelSheetCell(
                                text = if (q > 0.0) formatQty(q) else "0",
                                width = 90.dp,
                                bgColor = if (q > 0.0) YellowContainer else bg,
                                textColor = OnBlueContainer,
                                bold = q > 0.0
                            )
                        }
                    }
                }

                itemsIndexed(lineRows) { idx, row ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    Row {
                        ExcelSheetCell("خط", 55.dp, BlueContainer, OnBlueContainer, bold = true)
                        ExcelSheetCell(row.itemCode, 95.dp, bg, OnBlueContainer)
                        ExcelSheetCell("${row.groupKey}: ${row.itemName}", 180.dp, bg, OnBlueContainer, bold = true)
                        ExcelSheetCell(row.unit, 70.dp, bg, OnBlueContainer)
                        ExcelSheetCell(formatToman(row.unitPrice), 105.dp, bg, OnBlueContainer)
                        ExcelSheetCell("مقدار: ${formatQty(row.qty)}", 140.dp, YellowContainer, OnYellowContainer, bold = true)
                    }
                }

                itemsIndexed(extraRows) { idx, row ->
                    val bg = if (idx % 2 == 0) Color.White else GridStripeBg
                    Row {
                        ExcelSheetCell("اقلام", 55.dp, BlueContainer, OnBlueContainer, bold = true)
                        ExcelSheetCell(row.itemCode, 95.dp, bg, OnBlueContainer)
                        ExcelSheetCell("${row.groupKey}: ${row.itemName}", 180.dp, bg, OnBlueContainer, bold = true)
                        ExcelSheetCell(row.unit, 70.dp, bg, OnBlueContainer)
                        ExcelSheetCell(formatToman(row.unitPrice), 105.dp, bg, OnBlueContainer)
                        ExcelSheetCell("مقدار: ${formatQty(row.qty)}", 140.dp, YellowContainer, OnYellowContainer, bold = true)
                    }
                }
            }
        }
    }
}
