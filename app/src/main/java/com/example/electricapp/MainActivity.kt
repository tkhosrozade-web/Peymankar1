package com.example.electricapp

import android.net.Uri
import android.os.Bundle
import androidx.activity.ComponentActivity
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.animation.AnimatedVisibility
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.*
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.material.icons.Icons
import androidx.compose.material.icons.filled.*
import androidx.compose.material3.*
import androidx.compose.runtime.*
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.platform.LocalLayoutDirection
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.unit.LayoutDirection
import androidx.compose.ui.unit.dp

class MainActivity : ComponentActivity() {
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        setContent {
            CompositionLocalProvider(LocalLayoutDirection provides LayoutDirection.Rtl) {
                MaterialTheme {
                    ElectricNetworkApp()
                }
            }
        }
    }
}

@OptIn(ExperimentalMaterial3Api::class)
@Composable
fun ElectricNetworkApp() {
    var currentPage by remember { mutableIntStateOf(1) }

    // داده‌های خوانده‌شده از اکسل (همراه با چند نمونه پیش‌فرض برای تست اولیه)
    var excelDatabase by remember {
        mutableStateOf(
            listOf(
                ExcelMaterialItem("ترانس 25 سه فاز", "ترانسفورماتور 25 کیلوولت آمپر", 1, "دستگاه"),
                ExcelMaterialItem("ترانس 25 سه فاز", "کراس آرم ترانس", 2, "شاخه"),
                ExcelMaterialItem("1F", "مقره سوزنی 20 کیلوولت", 1, "عدد"),
                ExcelMaterialItem("3F", "مقره سوزنی 20 کیلوولت", 3, "عدد"),
                ExcelMaterialItem("جرقه گیر", "برقگیر 20 کیلوولت", 3, "عدد"),
                ExcelMaterialItem("کات اوت", "کات اوت فیوز 20 کیلوولت", 3, "عدد")
            )
        )
    }

    // اقلام انتخاب‌شده توسط کاربر در صفحه 1 (نام دسته -> تعداد انتخاب)
    val selectedCounts = remember { mutableStateMapOf<String, Int>() }

    Scaffold(
        topBar = {
            TopAppBar(
                title = {
                    Text(
                        when (currentPage) {
                            1 -> "صفحه ۱: انتخاب ترانس، خط و اقلام"
                            2 -> "صفحه ۲: لوازم موجود در بخش‌ها"
                            3 -> "صفحه ۳: خروجی نهایی اقلام"
                            else -> "صفحه ۴: لیست اقلام اکسل"
                        }
                    )
                },
                colors = TopAppBarDefaults.topAppBarColors(
                    containerColor = MaterialTheme.colorScheme.primaryContainer
                )
            )
        },
        bottomBar = {
            NavigationBar {
                NavigationBarItem(
                    selected = currentPage == 1,
                    onClick = { currentPage = 1 },
                    icon = { Icon(Icons.Default.List, contentDescription = null) },
                    label = { Text("۱. انتخاب") }
                )
                NavigationBarItem(
                    selected = currentPage == 2,
                    onClick = { currentPage = 2 },
                    icon = { Icon(Icons.Default.Build, contentDescription = null) },
                    label = { Text("۲. لوازم") }
                )
                NavigationBarItem(
                    selected = currentPage == 3,
                    onClick = { currentPage = 3 },
                    icon = { Icon(Icons.Default.CheckCircle, contentDescription = null) },
                    label = { Text("۳. خروجی") }
                )
                NavigationBarItem(
                    selected = currentPage == 4,
                    onClick = { currentPage = 4 },
                    icon = { Icon(Icons.Default.TableChart, contentDescription = null) },
                    label = { Text("۴. اکسل") }
                )
            }
        }
    ) { paddingValues ->
        Box(modifier = Modifier.padding(paddingValues).fillMaxSize()) {
            when (currentPage) {
                1 -> PageOneSelection(selectedCounts)
                2 -> PageTwoDetails(selectedCounts, excelDatabase)
                3 -> PageThreeSummary(selectedCounts, excelDatabase)
                4 -> PageFourExcelList(excelDatabase) { newList ->
                    excelDatabase = newList
                }
            }
        }
    }
}

@Composable
fun PageOneSelection(selectedCounts: MutableMap<String, Int>) {
    var expandTrans by remember { mutableStateOf(true) }
    var expandLine by remember { mutableStateOf(false) }
    var expandExtra by remember { mutableStateOf(false) }

    val transOptions = listOf(
        "ترانس 10", "ترانس 15", "ترانس 25", "ترانس 25 سه فاز",
        "ترانس 50 سه فاز", "ترانس 75 سه فاز", "ترانس 100 سه فاز",
        "ترانس 125 سه فاز", "ترانس 160 سه فاز", "ترانس 200 سه فاز",
        "ترانس 250 سه فاز", "ترانس 315 سه فاز"
    )
    val lineOptions = listOf("1F", "2F", "3F", "T")
    val extraOptions = listOf("جرقه گیر", "ارت", "موقت", "سکسیونر", "کات اوت")

    LazyColumn(
        modifier = Modifier.fillMaxSize().padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(10.dp)
    ) {
        item {
            ExpandableCategoryCard(
                title = "بخش ترانس",
                expanded = expandTrans,
                onToggle = { expandTrans = !expandTrans },
                items = transOptions,
                selectedCounts = selectedCounts
            )
        }
        item {
            ExpandableCategoryCard(
                title = "بخش خط",
                expanded = expandLine,
                onToggle = { expandLine = !expandLine },
                items = lineOptions,
                selectedCounts = selectedCounts
            )
        }
        item {
            ExpandableCategoryCard(
                title = "اقلام اضافی",
                expanded = expandExtra,
                onToggle = { expandExtra = !expandExtra },
                items = extraOptions,
                selectedCounts = selectedCounts
            )
        }
    }
}

@Composable
fun ExpandableCategoryCard(
    title: String,
    expanded: Boolean,
    onToggle: () -> Unit,
    items: List<String>,
    selectedCounts: MutableMap<String, Int>
) {
    Card(modifier = Modifier.fillMaxWidth()) {
        Column(modifier = Modifier.padding(12.dp)) {
            Row(
                modifier = Modifier.fillMaxWidth().clickable { onToggle() },
                horizontalArrangement = Arrangement.SpaceBetween,
                verticalAlignment = Alignment.CenterVertically
            ) {
                Text(title, style = MaterialTheme.typography.titleMedium, fontWeight = FontWeight.Bold)
                Icon(
                    imageVector = if (expanded) Icons.Default.KeyboardArrowUp else Icons.Default.KeyboardArrowDown,
                    contentDescription = null
                )
            }
            AnimatedVisibility(visible = expanded) {
                Column(modifier = Modifier.padding(top = 8.dp)) {
                    items.forEach { option ->
                        val count = selectedCounts[option] ?: 0
                        Row(
                            modifier = Modifier.fillMaxWidth().padding(vertical = 4.dp),
                            horizontalArrangement = Arrangement.SpaceBetween,
                            verticalAlignment = Alignment.CenterVertically
                        ) {
                            Text(option, modifier = Modifier.weight(1f))
                            Row(verticalAlignment = Alignment.CenterVertically) {
                                IconButton(onClick = {
                                    if (count > 0) selectedCounts[option] = count - 1
                                    if ((selectedCounts[option] ?: 0) == 0) selectedCounts.remove(option)
                                }) {
                                    Icon(Icons.Default.Remove, contentDescription = "کم کردن")
                                }
                                Text("$count", fontWeight = FontWeight.Bold)
                                IconButton(onClick = {
                                    selectedCounts[option] = count + 1
                                }) {
                                    Icon(Icons.Default.Add, contentDescription = "اضافه کردن")
                                }
                            }
                        }
                        HorizontalDivider()
                    }
                }
            }
        }
    }
}

@Composable
fun PageTwoDetails(
    selectedCounts: Map<String, Int>,
    excelDatabase: List<ExcelMaterialItem>
) {
    LazyColumn(
        modifier = Modifier.fillMaxSize().padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(8.dp)
    ) {
        if (selectedCounts.isEmpty()) {
            item { Text("هنوز موردی در صفحه ۱ انتخاب نشده است.") }
        } else {
            selectedCounts.forEach { (categoryName, multiplier) ->
                item {
                    Card(modifier = Modifier.fillMaxWidth()) {
                        Column(modifier = Modifier.padding(12.dp)) {
                            Text(
                                text = "$categoryName (تعداد انتخاب: $multiplier)",
                                style = MaterialTheme.typography.titleMedium,
                                fontWeight = FontWeight.Bold,
                                color = MaterialTheme.colorScheme.primary
                            )
                            Spacer(modifier = Modifier.height(6.dp))
                            val subItems = excelDatabase.filter { it.category == categoryName }
                            if (subItems.isEmpty()) {
                                Text("لوازمی برای این مورد در فایل اکسل تعریف نشده است.")
                            } else {
                                subItems.forEach { sub ->
                                    Text("• ${sub.itemName}: ${sub.quantity * multiplier} ${sub.unit}")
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
fun PageThreeSummary(
    selectedCounts: Map<String, Int>,
    excelDatabase: List<ExcelMaterialItem>
) {
    // تجمیع کل اقلام با نام مشابه
    val aggregated = mutableMapOf<String, Pair<Int, String>>()

    selectedCounts.forEach { (categoryName, multiplier) ->
        excelDatabase.filter { it.category == categoryName }.forEach { sub ->
            val currentQty = aggregated[sub.itemName]?.first ?: 0
            aggregated[sub.itemName] = Pair(currentQty + (sub.quantity * multiplier), sub.unit)
        }
    }

    LazyColumn(
        modifier = Modifier.fillMaxSize().padding(12.dp),
        verticalArrangement = Arrangement.spacedBy(8.dp)
    ) {
        item {
            Text(
                "لیست تجمیعی خروجی اقلام",
                style = MaterialTheme.typography.titleLarge,
                fontWeight = FontWeight.Bold
            )
        }
        if (aggregated.isEmpty()) {
            item { Text("موردی برای نمایش در خروجی وجود ندارد.") }
        } else {
            items(aggregated.toList()) { (itemName, qtyAndUnit) ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier.padding(12.dp).fillMaxWidth(),
                        horizontalArrangement = Arrangement.SpaceBetween
                    ) {
                        Text(itemName, fontWeight = FontWeight.Medium)
                        Text("${qtyAndUnit.first} ${qtyAndUnit.second}", fontWeight = FontWeight.Bold)
                    }
                }
            }
        }
    }
}

@Composable
fun PageFourExcelList(
    excelDatabase: List<ExcelMaterialItem>,
    onDataLoaded: (List<ExcelMaterialItem>) -> Unit
) {
    val context = LocalContext.current
    var statusMessage by remember { mutableStateOf("") }

    val filePicker = rememberLauncherForActivityResult(
        contract = ActivityResultContracts.OpenDocument()
    ) { uri: Uri? ->
        uri?.let {
            try {
                val loaded = ExcelReader.readExcelFromUri(context, it)
                if (loaded.isNotEmpty()) {
                    onDataLoaded(loaded)
                    statusMessage = "${loaded.size} ردیف با موفقیت از اکسل بارگذاری شد."
                } else {
                    statusMessage = "فایل اکسل خالی بود یا فرمت ستون‌ها صحیح نیست."
                }
            } catch (e: Exception) {
                statusMessage = "خطا در خواندن فایل: ${e.message}"
            }
        }
    }

    Column(modifier = Modifier.fillMaxSize().padding(12.dp)) {
        Button(
            onClick = {
                filePicker.launch(
                    arrayOf("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                )
            },
            modifier = Modifier.fillMaxWidth()
        ) {
            Icon(Icons.Default.UploadFile, contentDescription = null)
            Spacer(modifier = Modifier.width(8.dp))
            Text("انتخاب و بارگذاری فایل اکسل (.xlsx)")
        }

        if (statusMessage.isNotEmpty()) {
            Text(
                text = statusMessage,
                color = MaterialTheme.colorScheme.primary,
                modifier = Modifier.padding(vertical = 8.dp)
            )
        }

        Text(
            "فرمت ستون‌های اکسل: ستون A: نام بخش | ستون B: نام کالا | ستون C: تعداد | ستون D: واحد",
            style = MaterialTheme.typography.bodySmall,
            modifier = Modifier.padding(bottom = 8.dp)
        )

        LazyColumn(verticalArrangement = Arrangement.spacedBy(6.dp)) {
            items(excelDatabase) { item ->
                Card(modifier = Modifier.fillMaxWidth()) {
                    Row(
                        modifier = Modifier.padding(10.dp).fillMaxWidth(),
                        horizontalArrangement = Arrangement.SpaceBetween
                    ) {
                        Column(modifier = Modifier.weight(1f)) {
                            Text(item.itemName, fontWeight = FontWeight.Bold)
                            Text("بخش: ${item.category}", style = MaterialTheme.typography.bodySmall)
                        }
                        Text("${item.quantity} ${item.unit}")
                    }
                }
            }
        }
    }
}
