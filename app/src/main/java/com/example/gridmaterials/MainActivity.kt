package com.example.gridmaterials

import android.content.Context
import android.net.Uri
import android.os.Bundle
import androidx.activity.ComponentActivity
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.animation.AnimatedVisibility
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
import androidx.compose.material3.Card
import androidx.compose.material3.CardDefaults
import androidx.compose.material3.ExperimentalMaterial3Api
import androidx.compose.material3.Icon
import androidx.compose.material3.IconButton
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.NavigationBar
import androidx.compose.material3.NavigationBarItem
import androidx.compose.material3.OutlinedButton
import androidx.compose.material3.Scaffold
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.material3.TopAppBar
import androidx.compose.runtime.Composable
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateListOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.dp
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import java.util.UUID

data class SketchExcelItem(
    val section: String,
    val codeOrType: String,
    val title: String,
    val unit: String,
    val qty: Double
)

data class SketchOutputEntry(
    val id: String,
    val pageType: String,
    val section: String,
    val itemLabel: String,
    val qty: Double,
    val unit: String
)

private object SketchData {
    val transList = listOf("10", "15", "25", "50", "75")
    val lineList = listOf("1F", "2F", "3F", "T")
    val onlyItemsList = listOf("کنتور", "جرقه گیر", "برق گیر")

    val sampleExcel = listOf(
        SketchExcelItem("ترانس", "10", "اقلام ترانس 10", "عدد", 1.0),
        SketchExcelItem("ترانس", "15", "اقلام ترانس 15", "عدد", 1.0),
        SketchExcelItem("ترانس", "25", "اقلام ترانس 25", "عدد", 1.0),
        SketchExcelItem("ترانس", "50", "اقلام ترانس 50", "عدد", 1.0),
        SketchExcelItem("ترانس", "75", "اقلام ترانس 75", "عدد", 1.0),
        SketchExcelItem("خط", "1F", "اقلام خط 1F", "متر", 100.0),
        SketchExcelItem("خط", "2F", "اقلام خط 2F", "متر", 100.0),
        SketchExcelItem("خط", "3F", "اقلام خط 3F", "متر", 100.0),
        SketchExcelItem("خط", "T", "اقلام خط T", "متر", 100.0),
        SketchExcelItem("اقلام فقط", "کنتور", "کنتور", "عدد", 1.0),
        SketchExcelItem("اقلام فقط", "جرقه گیر", "جرقه گیر", "عدد", 1.0),
        SketchExcelItem("اقلام فقط", "برق گیر", "برق گیر", "عدد", 1.0)
    )
}

private fun parseSketchExcel(context: Context, uri: Uri): Result<List<SketchExcelItem>> {
    return runCatching {
        val stream = context.contentResolver.openInputStream(uri)
            ?: error("فایل اکسل باز نشد.")

        stream.use { input ->
            XSSFWorkbook(input).use { wb ->
                val sheet = wb.getSheetAt(0)
                val formatter = DataFormatter()
                val items = mutableListOf<SketchExcelItem>()

                for (r in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(r) ?: continue
                    val section = formatter.formatCellValue(row.getCell(0)).trim()
                    val code = formatter.formatCellValue(row.getCell(1)).trim()
                    val title = formatter.formatCellValue(row.getCell(2)).trim()
                    val unit = formatter.formatCellValue(row.getCell(3)).trim().ifEmpty { "عدد" }
                    val qty = formatter.formatCellValue(row.getCell(4)).trim()
                        .replace(",", ".")
                        .toDoubleOrNull() ?: 1.0

                    if (section.isEmpty() && code.isEmpty() && title.isEmpty()) continue

                    items.add(
                        SketchExcelItem(
                            section = section.ifEmpty { "ترانس" },
                            codeOrType = code.ifEmpty { title },
                            title = title.ifEmpty { code },
                            unit = unit,
                            qty = qty
                        )
                    )
                }
                items
            }
        }
    }
}

class MainActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent {
            MaterialTheme {
                SketchFourPagesApp()
            }
        }
    }
}

@OptIn(ExperimentalMaterial3Api::class)
@Composable
fun SketchFourPagesApp() {
    val context = LocalContext.current

    var currentPage by remember { mutableIntStateOf(0) }

    var transOpen by remember { mutableStateOf(true) }
    var lineOpen by remember { mutableStateOf(false) }
    var onlyItemsOpen by remember { mutableStateOf(false) }

    var excelItems by remember { mutableStateOf(SketchData.sampleExcel) }
    var excelSourceLabel by remember { mutableStateOf("نمونه پیش‌فرض") }
    var excelMessage by remember { mutableStateOf<String?>(null) }

    val page2CombinedOutput = remember { mutableStateListOf<SketchOutputEntry>() }
    val page3TransOutput = remember { mutableStateListOf<SketchOutputEntry>() }

    val pickExcelLauncher = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.GetContent()
    ) { uri: Uri? ->
        if (uri != null) {
            parseSketchExcel(context, uri)
                .onSuccess { rows ->
                    excelItems = rows
                    excelSourceLabel = uri.lastPathSegment ?: "فایل اکسل"
                    excelMessage = "${rows.size} قلم از اکسل بارگذاری شد."
                }
                .onFailure { err ->
                    excelMessage = "خطا: ${err.message}"
                }
        }
    }

    fun pushSelected(section: String, codeOrType: String) {
        val matches = excelItems.filter {
            it.codeOrType.equals(codeOrType, ignoreCase = true) ||
                it.title.equals(codeOrType, ignoreCase = true)
        }
        val entriesToAdd = if (matches.isNotEmpty()) {
            matches.map {
                SketchOutputEntry(
                    id = UUID.randomUUID().toString(),
                    pageType = "خروجی ترانس، خط و اقلام",
                    section = section,
                    itemLabel = it.title,
                    qty = it.qty,
                    unit = it.unit
                )
            }
        } else {
            listOf(
                SketchOutputEntry(
                    id = UUID.randomUUID().toString(),
                    pageType = "خروجی ترانس، خط و اقلام",
                    section = section,
                    itemLabel = codeOrType,
                    qty = 1.0,
                    unit = "عدد"
                )
            )
        }

        page2CombinedOutput.addAll(entriesToAdd)
        if (section == "ترانس") {
            page3TransOutput.addAll(
                entriesToAdd.map { it.copy(id = UUID.randomUUID().toString(), pageType = "خروجی ترانس") }
            )
        }
    }

    Scaffold(
        topBar = {
            val title = when (currentPage) {
                0 -> "صفحه ۱: ترانس، خط و اقلام فقط"
                1 -> "صفحه ۲: خروجی ترانس، خط و اقلام"
                2 -> "صفحه ۳: خروجی ترانس"
                else -> "صفحه ۴: خروجی ترانس، خط و ... (اکسل)"
            }
            TopAppBar(title = { Text(title, fontWeight = FontWeight.Bold) })
        },
        bottomBar = {
            NavigationBar {
                NavigationBarItem(
                    selected = currentPage == 0,
                    onClick = { currentPage = 0 },
                    icon = { Icon(Icons.Default.Bolt, contentDescription = null) },
                    label = { Text("۱") }
                )
                NavigationBarItem(
                    selected = currentPage == 1,
                    onClick = { currentPage = 1 },
                    icon = { Icon(Icons.Default.Outbox, contentDescription = null) },
                    label = { Text("۲") }
                )
                NavigationBarItem(
                    selected = currentPage == 2,
                    onClick = { currentPage = 2 },
                    icon = { Icon(Icons.AutoMirrored.Filled.ListAlt, contentDescription = null) },
                    label = { Text("۳") }
                )
                NavigationBarItem(
                    selected = currentPage == 3,
                    onClick = { currentPage = 3 },
                    icon = { Icon(Icons.Default.UploadFile, contentDescription = null) },
                    label = { Text("۴") }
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
                0 -> Page1SketchView(
                    transOpen = transOpen,
                    onToggleTrans = { transOpen = !transOpen },
                    lineOpen = lineOpen,
                    onToggleLine = { lineOpen = !lineOpen },
                    onlyItemsOpen = onlyItemsOpen,
                    onToggleOnlyItems = { onlyItemsOpen = !onlyItemsOpen },
                    onSelect = { sec, code -> pushSelected(sec, code) }
                )

                1 -> Page2CombinedView(
                    items = page2CombinedOutput,
                    onRemove = { id -> page2CombinedOutput.removeAll { it.id == id } },
                    onClear = { page2CombinedOutput.clear() }
                )

                2 -> Page3TransOnlyView(
                    items = page3TransOutput,
                    onRemove = { id -> page3TransOutput.removeAll { it.id == id } },
                    onClear = { page3TransOutput.clear() }
                )

                3 -> Page4ExcelView(
                    sourceLabel = excelSourceLabel,
                    statusMessage = excelMessage,
                    excelItems = excelItems,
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
private fun Page1SketchView(
    transOpen: Boolean,
    onToggleTrans: () -> Unit,
    lineOpen: Boolean,
    onToggleLine: () -> Unit,
    onlyItemsOpen: Boolean,
    onToggleOnlyItems: () -> Unit,
    onSelect: (String, String) -> Unit
) {
    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        item {
            SketchBoxCard(
                title = "ترانس",
                expanded = transOpen,
                onToggle = onToggleTrans,
                values = SketchData.transList,
                onItemClick = { onSelect("ترانس", it) }
            )
        }
        item {
            SketchBoxCard(
                title = "خط",
                expanded = lineOpen,
                onToggle = onToggleLine,
                values = SketchData.lineList,
                onItemClick = { onSelect("خط", it) }
            )
        }
        item {
            SketchBoxCard(
                title = "اقلام فقط",
                expanded = onlyItemsOpen,
                onToggle = onToggleOnlyItems,
                values = SketchData.onlyItemsList,
                onItemClick = { onSelect("اقلام فقط", it) }
            )
        }
    }
}

@Composable
private fun SketchBoxCard(
    title: String,
    expanded: Boolean,
    onToggle: () -> Unit,
    values: List<String>,
    onItemClick: (String) -> Unit
) {
    Card(
        modifier = Modifier.fillMaxWidth(),
        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.surfaceVariant)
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
                Text(title, style = MaterialTheme.typography.titleMedium, fontWeight = FontWeight.Bold)
                Icon(
                    imageVector = if (expanded) Icons.Default.ExpandLess else Icons.Default.ExpandMore,
                    contentDescription = null
                )
            }
            AnimatedVisibility(visible = expanded) {
                Column(
                    modifier = Modifier
                        .fillMaxWidth()
                        .padding(start = 16.dp, end = 16.dp, bottom = 16.dp),
                    verticalArrangement = Arrangement.spacedBy(8.dp)
                ) {
                    values.forEach { v ->
                        OutlinedButton(
                            onClick = { onItemClick(v) },
                            modifier = Modifier.fillMaxWidth()
                        ) {
                            Text(v)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page2CombinedView(
    items: List<SketchOutputEntry>,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
) {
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
            Text("خروجی ترانس، خط و اقلام (${items.size})", fontWeight = FontWeight.Bold)
            if (items.isNotEmpty()) {
                TextButton(onClick = onClear) { Text("پاک کردن") }
            }
        }
        LazyColumn(verticalArrangement = Arrangement.spacedBy(8.dp)) {
            items(items, key = { it.id }) { entry ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(12.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Column(modifier = Modifier.weight(1f)) {
                            Text(entry.itemLabel, fontWeight = FontWeight.Bold)
                            Text("بخش: ${entry.section} | مقدار: ${entry.qty} ${entry.unit}")
                        }
                        IconButton(onClick = { onRemove(entry.id) }) {
                            Icon(Icons.Default.Delete, contentDescription = null)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page3TransOnlyView(
    items: List<SketchOutputEntry>,
    onRemove: (String) -> Unit,
    onClear: () -> Unit
) {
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
            Text("خروجی ترانس (${items.size})", fontWeight = FontWeight.Bold)
            if (items.isNotEmpty()) {
                TextButton(onClick = onClear) { Text("پاک کردن") }
            }
        }
        LazyColumn(verticalArrangement = Arrangement.spacedBy(8.dp)) {
            items(items, key = { it.id }) { entry ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(12.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Column(modifier = Modifier.weight(1f)) {
                            Text(entry.itemLabel, fontWeight = FontWeight.Bold)
                            Text("مقدار: ${entry.qty} ${entry.unit}")
                        }
                        IconButton(onClick = { onRemove(entry.id) }) {
                            Icon(Icons.Default.Delete, contentDescription = null)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun Page4ExcelView(
    sourceLabel: String,
    statusMessage: String?,
    excelItems: List<SketchExcelItem>,
    onPickFile: () -> Unit
) {
    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        Button(onClick = onPickFile, modifier = Modifier.fillMaxWidth()) {
            Icon(Icons.Default.UploadFile, contentDescription = null)
            Spacer(modifier = Modifier.width(8.dp))
            Text("انتخاب فایل اکسل (.xlsx)")
        }
        Text("منبع فعلی: $sourceLabel")
        if (statusMessage != null) {
            Text(statusMessage, color = MaterialTheme.colorScheme.primary)
        }
        LazyColumn(verticalArrangement = Arrangement.spacedBy(8.dp)) {
            items(excelItems) { row ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Column(modifier = Modifier.padding(12.dp)) {
                        Text(row.title, fontWeight = FontWeight.Bold)
                        Text("${row.section} - ${row.codeOrType} | ${row.qty} ${row.unit}")
                    }
                }
            }
        }
    }
}
