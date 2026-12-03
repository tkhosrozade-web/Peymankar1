package com.example.gridmaterials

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
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.material.icons.Icons
import androidx.compose.material.icons.filled.AssignmentTurnedIn
import androidx.compose.material.icons.filled.Bolt
import androidx.compose.material.icons.filled.Build
import androidx.compose.material.icons.filled.Delete
import androidx.compose.material.icons.filled.ExpandLess
import androidx.compose.material.icons.filled.ExpandMore
import androidx.compose.material.icons.filled.TableChart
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
import androidx.compose.material3.OutlinedTextField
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
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.unit.dp
import java.util.UUID

class MainActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent {
            MaterialTheme {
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

    var transformerExpanded by remember { mutableStateOf(true) }
    var lineExpanded by remember { mutableStateOf(false) }
    var extraExpanded by remember { mutableStateOf(false) }

    var selectedSubType by remember { mutableStateOf<String?>(null) }
    var selectedMainCategory by remember { mutableStateOf<MainCategory?>(null) }

    var excelRows by remember { mutableStateOf(DefaultCatalog.sampleExcelRows) }
    var excelFileName by remember { mutableStateOf<String?>("لیست نمونه داخلی") }
    var excelStatusMessage by remember { mutableStateOf<String?>(null) }

    val outputItems = remember { mutableStateListOf<SelectedOutputItem>() }

    val excelPickerLauncher = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.GetContent()
    ) { uri: Uri? ->
        if (uri != null) {
            readExcelFromUri(context, uri)
                .onSuccess { rows ->
                    excelRows = rows
                    excelFileName = uri.lastPathSegment ?: "فایل اکسل"
                    excelStatusMessage = "تعداد ${rows.size} ردیف با موفقیت از اکسل بارگذاری شد."
                }
                .onFailure { err ->
                    excelStatusMessage = "خطا در خواندن اکسل: ${err.message}"
                }
        }
    }

    val transformerOptions = remember(excelRows) {
        val fromExcel = excelRows
            .filter {
                it.category.contains("ترانس", ignoreCase = true) ||
                    it.subType.contains("ترانس", ignoreCase = true)
            }
            .map { it.subType }
            .distinct()
        if (fromExcel.isNotEmpty()) fromExcel else DefaultCatalog.transformers
    }

    val lineOptions = remember(excelRows) {
        val fromExcel = excelRows
            .filter {
                it.category.contains("خط", ignoreCase = true) ||
                    it.subType in DefaultCatalog.lines
            }
            .map { it.subType }
            .distinct()
        if (fromExcel.isNotEmpty()) fromExcel else DefaultCatalog.lines
    }

    val extraOptions = remember(excelRows) {
        val fromExcel = excelRows
            .filter {
                it.category.contains("اضاف", ignoreCase = true) ||
                    it.subType in DefaultCatalog.extraItems
            }
            .map { it.subType }
            .distinct()
        if (fromExcel.isNotEmpty()) fromExcel else DefaultCatalog.extraItems
    }

    fun addMatchedExcelItemsToOutput(targetSubType: String, groupLabel: String, multiplier: Double = 1.0) {
        val matched = excelRows.filter {
            it.subType.equals(targetSubType, ignoreCase = true) ||
                it.itemName.equals(targetSubType, ignoreCase = true)
        }
        if (matched.isNotEmpty()) {
            matched.forEach { row ->
                outputItems.add(
                    SelectedOutputItem(
                        id = UUID.randomUUID().toString(),
                        sourceGroup = groupLabel,
                        subType = targetSubType,
                        itemName = row.itemName,
                        unit = row.unit,
                        count = row.quantity * multiplier
                    )
                )
            }
        } else {
            outputItems.add(
                SelectedOutputItem(
                    id = UUID.randomUUID().toString(),
                    sourceGroup = groupLabel,
                    subType = targetSubType,
                    itemName = targetSubType,
                    unit = "عدد",
                    count = multiplier
                )
            )
        }
    }

    Scaffold(
        topBar = {
            val pageTitle = when (currentPage) {
                0 -> "صفحه ۱: ترانس، خط و اقلام اضافی"
                1 -> "صفحه ۲: لوازم موجود"
                2 -> "صفحه ۳: خروجی اقلام"
                else -> "صفحه ۴: لیست اقلام و اکسل"
            }
            TopAppBar(
                title = { Text(pageTitle, fontWeight = FontWeight.Bold) }
            )
        },
        bottomBar = {
            NavigationBar {
                NavigationBarItem(
                    selected = currentPage == 0,
                    onClick = { currentPage = 0 },
                    icon = { Icon(Icons.Default.Bolt, contentDescription = null) },
                    label = { Text("۱. بخش‌ها") }
                )
                NavigationBarItem(
                    selected = currentPage == 1,
                    onClick = { currentPage = 1 },
                    icon = { Icon(Icons.Default.Build, contentDescription = null) },
                    label = { Text("۲. لوازم") }
                )
                NavigationBarItem(
                    selected = currentPage == 2,
                    onClick = { currentPage = 2 },
                    icon = { Icon(Icons.Default.AssignmentTurnedIn, contentDescription = null) },
                    label = { Text("۳. خروجی") }
                )
                NavigationBarItem(
                    selected = currentPage == 3,
                    onClick = { currentPage = 3 },
                    icon = { Icon(Icons.Default.TableChart, contentDescription = null) },
                    label = { Text("۴. لیست/اکسل") }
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
                0 -> PageOneSections(
                    transformerExpanded = transformerExpanded,
                    onToggleTransformer = { transformerExpanded = !transformerExpanded },
                    lineExpanded = lineExpanded,
                    onToggleLine = { lineExpanded = !lineExpanded },
                    extraExpanded = extraExpanded,
                    onToggleExtra = { extraExpanded = !extraExpanded },
                    transformerOptions = transformerOptions,
                    lineOptions = lineOptions,
                    extraOptions = extraOptions,
                    selectedSubType = selectedSubType,
                    onSelectItem = { category, subType ->
                        selectedMainCategory = category
                        selectedSubType = subType
                        addMatchedExcelItemsToOutput(subType, category.title)
                    },
                    onGoToEquipmentPage = { currentPage = 1 }
                )

                1 -> PageTwoEquipment(
                    selectedMainCategory = selectedMainCategory,
                    selectedSubType = selectedSubType,
                    excelRows = excelRows,
                    onAddEquipmentToOutput = { itemName, unit, qty ->
                        val groupName = selectedSubType ?: (selectedMainCategory?.title ?: "لوازم موجود")
                        outputItems.add(
                            SelectedOutputItem(
                                id = UUID.randomUUID().toString(),
                                sourceGroup = "لوازم موجود ($groupName)",
                                subType = groupName,
                                itemName = itemName,
                                unit = unit,
                                count = qty
                            )
                        )
                    },
                    onGoToOutputPage = { currentPage = 2 }
                )

                2 -> PageThreeOutput(
                    outputItems = outputItems,
                    onRemoveItem = { id -> outputItems.removeAll { it.id == id } },
                    onClearAll = { outputItems.clear() }
                )

                3 -> PageFourExcelList(
                    excelFileName = excelFileName,
                    statusMessage = excelStatusMessage,
                    excelRows = excelRows,
                    onPickExcelFile = {
                        excelPickerLauncher.launch(
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    }
                )
            }
        }
    }
}

@Composable
private fun PageOneSections(
    transformerExpanded: Boolean,
    onToggleTransformer: () -> Unit,
    lineExpanded: Boolean,
    onToggleLine: () -> Unit,
    extraExpanded: Boolean,
    onToggleExtra: () -> Unit,
    transformerOptions: List<String>,
    lineOptions: List<String>,
    extraOptions: List<String>,
    selectedSubType: String?,
    onSelectItem: (MainCategory, String) -> Unit,
    onGoToEquipmentPage: () -> Unit
) {
    LazyColumn(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        if (selectedSubType != null) {
            item {
                Card(
                    colors = CardDefaults.cardColors(
                        containerColor = MaterialTheme.colorScheme.secondaryContainer
                    )
                ) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(12.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Text(
                            text = "انتخاب اخیر: $selectedSubType (به خروجی اضافه شد)",
                            modifier = Modifier.weight(1f)
                        )
                        Spacer(modifier = Modifier.width(8.dp))
                        Button(onClick = onGoToEquipmentPage) {
                            Text("صفحه لوازم")
                        }
                    }
                }
            }
        }

        item {
            ExpandableGroupCard(
                title = "بخش ترانس",
                expanded = transformerExpanded,
                onToggle = onToggleTransformer,
                items = transformerOptions,
                onItemClick = { onSelectItem(MainCategory.TRANSFORMER, it) }
            )
        }

        item {
            ExpandableGroupCard(
                title = "بخش خط",
                expanded = lineExpanded,
                onToggle = onToggleLine,
                items = lineOptions,
                onItemClick = { onSelectItem(MainCategory.LINE, it) }
            )
        }

        item {
            ExpandableGroupCard(
                title = "بخش اقلام اضافی",
                expanded = extraExpanded,
                onToggle = onToggleExtra,
                items = extraOptions,
                onItemClick = { onSelectItem(MainCategory.EXTRA_ITEMS, it) }
            )
        }
    }
}

@Composable
private fun ExpandableGroupCard(
    title: String,
    expanded: Boolean,
    onToggle: () -> Unit,
    items: List<String>,
    onItemClick: (String) -> Unit
) {
    Card(modifier = Modifier.fillMaxWidth()) {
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
                    items.forEach { label ->
                        OutlinedButton(
                            onClick = { onItemClick(label) },
                            modifier = Modifier.fillMaxWidth()
                        ) {
                            Text(label)
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun PageTwoEquipment(
    selectedMainCategory: MainCategory?,
    selectedSubType: String?,
    excelRows: List<ExcelItemRow>,
    onAddEquipmentToOutput: (String, String, Double) -> Unit,
    onGoToOutputPage: () -> Unit
) {
    val equipmentList = remember(excelRows, selectedSubType) {
        val fromExcel = excelRows
            .filter {
                it.category.contains("لوازم", ignoreCase = true) ||
                    (selectedSubType != null && it.subType.equals(selectedSubType, ignoreCase = true))
            }
            .map { it.itemName to it.unit }
            .distinct()

        if (fromExcel.isNotEmpty()) fromExcel
        else DefaultCatalog.defaultEquipment.map { it to "عدد" }
    }

    var qtyInput by remember { mutableStateOf("1") }
    var feedbackText by remember { mutableStateOf<String?>(null) }

    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        Text(
            text = "مورد فعال: ${selectedSubType ?: selectedMainCategory?.title ?: "انتخاب نشده"}",
            style = MaterialTheme.typography.titleMedium,
            fontWeight = FontWeight.Bold
        )

        OutlinedTextField(
            value = qtyInput,
            onValueChange = { qtyInput = it },
            label = { Text("مقدار / تعداد") },
            keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Decimal),
            modifier = Modifier.fillMaxWidth()
        )

        if (feedbackText != null) {
            Text(
                text = feedbackText!!,
                color = MaterialTheme.colorScheme.primary,
                style = MaterialTheme.typography.bodyMedium
            )
        }

        LazyColumn(
            modifier = Modifier.weight(1f),
            verticalArrangement = Arrangement.spacedBy(8.dp)
        ) {
            items(equipmentList) { (name, unit) ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier
                            .fillMaxWidth()
                            .padding(12.dp),
                        horizontalArrangement = Arrangement.SpaceBetween,
                        verticalAlignment = Alignment.CenterVertically
                    ) {
                        Column(modifier = Modifier.weight(1f)) {
                            Text(name, fontWeight = FontWeight.SemiBold)
                            Text("واحد: $unit", style = MaterialTheme.typography.bodySmall)
                        }
                        Button(onClick = {
                            val amount = qtyInput.replace(",", ".").toDoubleOrNull() ?: 1.0
                            onAddEquipmentToOutput(name, unit, amount)
                            feedbackText = "«$name» با مقدار $amount $unit به خروجی اضافه شد."
                        }) {
                            Text("ثبت")
                        }
                    }
                }
            }
        }

        Button(
            onClick = onGoToOutputPage,
            modifier = Modifier.fillMaxWidth()
        ) {
            Text("مشاهده صفحه ۳ (خروجی اقلام)")
        }
    }
}

@Composable
private fun PageThreeOutput(
    outputItems: List<SelectedOutputItem>,
    onRemoveItem: (String) -> Unit,
    onClearAll: () -> Unit
) {
    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        Row(
            modifier = Modifier.fillMaxWidth(),
            horizontalArrangement = Arrangement.SpaceBetween,
            verticalAlignment = Alignment.CenterVertically
        ) {
            Text(
                text = "اقلام خروجی (${outputItems.size})",
                style = MaterialTheme.typography.titleMedium,
                fontWeight = FontWeight.Bold
            )
            if (outputItems.isNotEmpty()) {
                TextButton(onClick = onClearAll) {
                    Text("پاک کردن همه")
                }
            }
        }

        if (outputItems.isEmpty()) {
            Box(modifier = Modifier.fillMaxSize(), contentAlignment = Alignment.Center) {
                Text("هنوز قلمی به خروجی اضافه نشده است.")
            }
        } else {
            LazyColumn(
                modifier = Modifier.fillMaxSize(),
                verticalArrangement = Arrangement.spacedBy(8.dp)
            ) {
                items(outputItems, key = { it.id }) { item ->
                    Card(modifier = Modifier.fillMaxWidth()) {
                        Row(
                            modifier = Modifier
                                .fillMaxWidth()
                                .padding(12.dp),
                            horizontalArrangement = Arrangement.SpaceBetween,
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Column(modifier = Modifier.weight(1f)) {
                                Text(item.itemName, fontWeight = FontWeight.Bold)
                                Text(
                                    text = "${item.sourceGroup} | ${item.subType}",
                                    style = MaterialTheme.typography.bodySmall
                                )
                                Text(
                                    text = "مقدار: ${item.count} ${item.unit}",
                                    style = MaterialTheme.typography.bodyMedium
                                )
                            }
                            IconButton(onClick = { onRemoveItem(item.id) }) {
                                Icon(Icons.Default.Delete, contentDescription = "حذف")
                            }
                        }
                    }
                }
            }
        }
    }
}

@Composable
private fun PageFourExcelList(
    excelFileName: String?,
    statusMessage: String?,
    excelRows: List<ExcelItemRow>,
    onPickExcelFile: () -> Unit
) {
    Column(
        modifier = Modifier
            .fillMaxSize()
            .padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        Button(
            onClick = onPickExcelFile,
            modifier = Modifier.fillMaxWidth()
        ) {
            Icon(Icons.Default.UploadFile, contentDescription = null)
            Spacer(modifier = Modifier.width(8.dp))
            Text("انتخاب فایل ورودی اکسل (.xlsx)")
        }

        Text("فایل فعال: ${excelFileName ?: "هیچ فایلی انتخاب نشده"}")

        if (statusMessage != null) {
            Text(
                text = statusMessage,
                color = MaterialTheme.colorScheme.primary,
                style = MaterialTheme.typography.bodySmall
            )
        }

        Text(
            text = "ساختار ستون‌های اکسل: ستون A = بخش (ترانس / خط / اقلام اضافی / لوازم)، ستون B = نوع/ظرفیت (مثلا ترانس 50 سه فاز یا 1F)، ستون C = نام قلم، ستون D = واحد، ستون E = مقدار",
            style = MaterialTheme.typography.bodySmall
        )

        LazyColumn(
            modifier = Modifier.fillMaxSize(),
            verticalArrangement = Arrangement.spacedBy(8.dp)
        ) {
            items(excelRows) { row ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Column(modifier = Modifier.padding(12.dp)) {
                        Text(row.itemName, fontWeight = FontWeight.Bold)
                        Text("بخش: ${row.category} | زیربخش: ${row.subType}")
                        Text("مقدار: ${row.quantity} ${row.unit}", style = MaterialTheme.typography.bodySmall)
                    }
                }
            }
        }
    }
}
