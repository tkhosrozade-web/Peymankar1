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
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Arrangement
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.width
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.material.icons.Icons
import androidx.compose.material.icons.automirrored.filled.ListAlt
import androidx.compose.material.icons.filled.Bolt
import androidx.compose.material.icons.filled.Delete
import androidx.compose.material.icons.filled.ExpandLess
import androidx.compose.material.icons.filled.ExpandMore
import androidx.compose.material.icons.filled.Outbox
import androidx.compose.material.icons.filled.UploadFile
import androidx.compose.material3.Button
import androidx.compose.material3.ButtonDefaults
import androidx.compose.material3.Card
import androidx.compose.material3.CardDefaults
import androidx.compose.material3.ExperimentalMaterial3Api
import androidx.compose.material3.Icon
import androidx.compose.material3.IconButton
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.NavigationBar
import androidx.compose.material3.NavigationBarItem
import androidx.compose.material3.NavigationBarItemDefaults
import androidx.compose.material3.OutlinedButton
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
import androidx.compose.ui.unit.dp
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.text.NumberFormat
import java.util.Locale
import java.util.UUID

// پالت رنگی آبی و زرد
private val BluePrimary = Color(0xFF0D47A1)
private val OnBluePrimary = Color(0xFFFFFFFF)
private val BlueContainer = Color(0xFFE3F2FD)
private val OnBlueContainer = Color(0xFF0A2E66)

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

private object DefaultCatalog {
    val transformerHeaders = listOf(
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

    val lineOptions = listOf("1F", "2F", "3F", "T")
    val extraOnlyOptions = listOf("کنتور", "جرقه گیر", "برق گیر")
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
    sheet: org.apache.poi.ss.usermodel.Sheet?,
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

                // ۱. شیت ترانس‌ها (فاکتور فروش یا شیت اول)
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

                // ۲. شیت خط (اختیاری)
                val lineSheet = wb.getSheet("خط") ?: wb.getSheet("Line")
                val parsedLines = parseSimpleGroupSheet(lineSheet, formatter, "خط")
                val extractedLineHeaders = parsedLines.map { it.groupKey }.distinct()
                    .ifEmpty { DefaultCatalog.lineOptions }

                // ۳. شیت اقلام فقط (اختیاری)
                val extraSheet = wb.getSheet("اقلام فقط") ?: wb.getSheet("Extra")
                val parsedExtras = parseSimpleGroupSheet(extraSheet, formatter, "اقلام فقط")
                val extractedExtraHeaders = parsedExtras.map { it.groupKey }.distinct()
                    .ifEmpty { DefaultCatalog.extraOnlyOptions }

                LoadedWorkbookCatalog(
                    transformerHeaders = transformerCols.map { it.second }.ifEmpty { DefaultCatalog.transformerHeaders },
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

    var transformerHeaders by remember { mutableStateOf(DefaultCatalog.transformerHeaders) }
    var transformerRows by remember { mutableStateOf<List<TransformerMaterialRow>>(emptyList()) }

    var lineHeaders by remember { mutableStateOf(DefaultCatalog.lineOptions) }
    var lineRows by remember { mutableStateOf<List<SimpleGroupMaterialRow>>(emptyList()) }

    var extraHeaders by remember { mutableStateOf(DefaultCatalog.extraOnlyOptions) }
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

    fun addTransformerSelection(transformerName: String) {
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
                    qty = qty,
                    unitPrice = row.unitPrice
                )
            } else {
                null
            }
        }

        if (matchingItems.isNotEmpty()) {
            page2CombinedOutput.addAll(matchingItems)
            page3TransOutput.addAll(
                matchingItems.map { it.copy(id = UUID.randomUUID().toString()) }
            )
            excelStatus = "$transformerName: ${matchingItems.size} قلم از اکسل استخراج شد."
        } else {
            val fallback = OutputItemEntry(
                id = UUID.randomUUID().toString(),
                section = "ترانس",
                subLabel = transformerName,
                itemCode = "-",
                itemName = transformerName,
                unit = "دستگاه",
                qty = 1.0,
                unitPrice = 0.0
            )
            page2CombinedOutput.add(fallback)
            page3TransOutput.add(fallback.copy(id = UUID.randomUUID().toString()))
            excelStatus = if (transformerRows.isEmpty()) {
                "فایلی بارگذاری نشده؛ $transformerName به صورت پیش‌فرض ثبت شد."
            } else {
                "برای $transformerName در فایل اکسل مقدار بزرگ‌تر از صفر ثبت نشده بود."
            }
        }
    }

    fun addGroupSelection(sectionName: String, label: String, rowsSource: List<SimpleGroupMaterialRow>) {
        val matched = rowsSource.filter {
            it.groupKey.equals(label, ignoreCase = true) ||
                it.itemName.equals(label, ignoreCase = true)
        }
        if (matched.isNotEmpty()) {
            val entries = matched.map { item ->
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
            }
            page2CombinedOutput.addAll(entries)
            excelStatus = "$sectionName ($label): ${entries.size} قلم از اکسل اضافه شد."
        } else {
            page2CombinedOutput.add(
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
                    onSelectTransformer = { addTransformerSelection(it) },
                    onSelectLine = { addGroupSelection("خط", it, lineRows) },
                    onSelectExtraItem = { addGroupSelection("اقلام فقط", it, extraRows) }
                )

                1 -> Page2CombinedOutput(
                    items = page2CombinedOutput,
                    onRemove = { id -> page2CombinedOutput.removeAll { it.id == id } },
                    onClear = { page2CombinedOutput.clear() }
                )

                2 -> Page3TransformerOutput(
                    items = page3TransOutput,
                    onRemove = { id -> page3TransOutput.removeAll { it.id == id } },
                    onClear = { page3TransOutput.clear() }
                )

                3 -> Page4ExcelInput(
                    sourceLabel = excelSourceLabel,
                    statusMessage = excelStatus,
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
private fun Page2CombinedOutput(
    items: List<OutputItemEntry>,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
) {
    val grandTotal = items.sumOf { it.totalPrice }

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.SpaceBetween,
            verticalAlignment = Alignment.CenterVertically
        ) {
            Text(
                "خروجی ترانس، خط و اقلام (${items.size})",
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.primary
            )
            if (items.isNotEmpty()) {
                TextButton(onClick = onClear) { Text("پاک کردن") }
            }
        }

        if (grandTotal > 0.0) {
            Card(
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
                modifier = Modifier.fillMaxWidth()
            ) {
                Text(
                    text = "جمع کل: ${formatToman(grandTotal)} تومان",
                    modifier = Modifier.padding(12.dp),
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.onSecondary
                )
            }
        }

        LazyColumn(verticalArrangement = Arrangement.spacedBy(8.dp)) {
            items(items, key = { it.id }) { entry ->
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surface)
                ) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(12.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Column(modifier = Modifier.weight(1f)) {
                            Text(entry.itemName, fontWeight = FontWeight.Bold)
                            Text("بخش: ${entry.section} | ${entry.subLabel} | کد: ${entry.itemCode}")
                            Text(
                                text = "تعداد: ${entry.qty} ${entry.unit} | فی: ${formatToman(entry.unitPrice)} | جمع: ${formatToman(entry.totalPrice)} تومان",
                                style = MaterialTheme.typography.bodySmall
                            )
                        }
                        IconButton(onClick = { onRemove(entry.id) }) {
                            Icon(Icons.Default.Delete, contentDescription = null, tint = MaterialTheme.colorScheme.primary)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page3TransformerOutput(
    items: List<OutputItemEntry>,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
) {
    val grandTotal = items.sumOf { it.totalPrice }

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.SpaceBetween,
            verticalAlignment = Alignment.CenterVertically
        ) {
            Text(
                "خروجی ترانس (${items.size})",
                fontWeight = FontWeight.Bold,
                color = MaterialTheme.colorScheme.primary
            )
            if (items.isNotEmpty()) {
                TextButton(onClick = onClear) { Text("پاک کردن") }
            }
        }

        if (grandTotal > 0.0) {
            Card(
                colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.secondary),
                modifier = Modifier.fillMaxWidth()
            ) {
                Text(
                    text = "جمع کل ترانس‌ها: ${formatToman(grandTotal)} تومان",
                    modifier = Modifier.padding(12.dp),
                    fontWeight = FontWeight.Bold,
                    color = MaterialTheme.colorScheme.onSecondary
                )
            }
        }

        LazyColumn(verticalArrangement = Arrangement.spacedBy(8.dp)) {
            items(items, key = { it.id }) { entry ->
                Card(
                    modifier = Modifier.fillMaxWidth(),
                    colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surface)
                ) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(12.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Column(modifier = Modifier.weight(1f)) {
                            Text(entry.itemName, fontWeight = FontWeight.Bold)
                            Text("${entry.subLabel} | کد: ${entry.itemCode}")
                            Text(
                                text = "تعداد: ${entry.qty} ${entry.unit} | جمع: ${formatToman(entry.totalPrice)} تومان",
                                style = MaterialTheme.typography.bodySmall
                            )
                        }
                        IconButton(onClick = { onRemove(entry.id) }) {
                            Icon(Icons.Default.Delete, contentDescription = null, tint = MaterialTheme.colorScheme.primary)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page4ExcelInput(
    sourceLabel: String,
    statusMessage: String?,
    transformerRows: List<TransformerMaterialRow>,
    lineRows: List<SimpleGroupMaterialRow>,
    extraRows: List<SimpleGroupMaterialRow>,
    onPickFile: () -> Unit
) {
    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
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
            Text(statusMessage, color = MaterialTheme.colorScheme.primary)
        }

        LazyColumn(verticalArrangement = Arrangement.spacedBy(8.dp)) {
            items(transformerRows) { row ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Column(modifier = Modifier.padding(12.dp)) {
                        Text("[ترانس] ${row.rowNumber}. ${row.itemName}", fontWeight = FontWeight.Bold)
                        Text("کد: ${row.itemCode} | واحد: ${row.unit} | قیمت واحد: ${formatToman(row.unitPrice)} تومان")
                    }
                }
            }
            items(lineRows) { row ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Column(modifier = Modifier.padding(12.dp)) {
                        Text("[خط - ${row.groupKey}] ${row.itemName}", fontWeight = FontWeight.Bold)
                        Text("کد: ${row.itemCode} | مقدار: ${row.qty} ${row.unit} | فی: ${formatToman(row.unitPrice)} تومان")
                    }
                }
            }
            items(extraRows) { row ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Column(modifier = Modifier.padding(12.dp)) {
                        Text("[اقلام فقط - ${row.groupKey}] ${row.itemName}", fontWeight = FontWeight.Bold)
                        Text("کد: ${row.itemCode} | مقدار: ${row.qty} ${row.unit} | فی: ${formatToman(row.unitPrice)} تومان")
                    }
                }
            }
        }
    }
}
