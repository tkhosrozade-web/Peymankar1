package com.example.gridmaterials

import android.content.Context
import android.net.Uri
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.xssf.usermodel.XSSFWorkbook

enum class MainCategory(val title: String) {
    TRANSFORMER("ترانس"),
    LINE("خط"),
    EXTRA_ITEMS("اقلام اضافی")
}

data class ExcelItemRow(
    val category: String,
    val subType: String,
    val itemName: String,
    val unit: String,
    val quantity: Double
)

data class SelectedOutputItem(
    val id: String,
    val sourceGroup: String,
    val subType: String,
    val itemName: String,
    val unit: String,
    val count: Double
)

object DefaultCatalog {
    val transformers = listOf(
        "ترانس 10",
        "ترانس 15",
        "ترانس 25",
        "ترانس 25 سه فاز",
        "ترانس 50 سه فاز",
        "ترانس 75 سه فاز",
        "ترانس 100 سه فاز",
        "ترانس 125 سه فاز",
        "ترانس 160 سه فاز",
        "ترانس 200 سه فاز",
        "ترانس 250 سه فاز",
        "ترانس 315 سه فاز"
    )

    val lines = listOf("1F", "2F", "3F", "T")

    val extraItems = listOf("جرقه گیر", "ارت", "موقت", "سکسیونر", "کات اوت")

    val defaultEquipment = listOf(
        "مقره استوانه‌ای",
        "سرکابل فشار متوسط",
        "کابل خودنگهدار",
        "کلمپ انشعاب",
        "سیم مسی ارت",
        "چاه ارت و بنتونیت",
        "فیوز کات‌اوت",
        "صاعقه‌گیر (جرقه گیر)"
    )

    val sampleExcelRows = listOf(
        ExcelItemRow("ترانس", "ترانس 50 سه فاز", "مقره فشار متوسط", "عدد", 3.0),
        ExcelItemRow("ترانس", "ترانس 50 سه فاز", "صاعقه‌گیر 24kV", "عدد", 3.0),
        ExcelItemRow("ترانس", "ترانس 100 سه فاز", "سرکابل حرارتی", "ست", 1.0),
        ExcelItemRow("خط", "1F", "کابل خودنگهدار تک‌فاز", "متر", 100.0),
        ExcelItemRow("خط", "3F", "کابل خودنگهدار سه‌فاز", "متر", 100.0),
        ExcelItemRow("اقلام اضافی", "جرقه گیر", "بدنه و پایه جرقه گیر", "عدد", 1.0),
        ExcelItemRow("اقلام اضافی", "ارت", "صفحه مسی و بنتونیت", "دستگاه", 1.0),
        ExcelItemRow("اقلام اضافی", "سکسیونر", "تیغه سکسیونر فشار متوسط", "دستگاه", 1.0),
        ExcelItemRow("اقلام اضافی", "کات اوت", "لوله کات اوت و فیوز", "دستگاه", 1.0)
    )
}

fun readExcelFromUri(context: Context, uri: Uri): Result<List<ExcelItemRow>> {
    return runCatching {
        val inputStream = context.contentResolver.openInputStream(uri)
            ?: error("امکان باز کردن فایل اکسل وجود ندارد.")

        inputStream.use { stream ->
            XSSFWorkbook(stream).use { workbook ->
                val sheet = workbook.getSheetAt(0)
                val formatter = DataFormatter()
                val result = mutableListOf<ExcelItemRow>()

                for (rowIndex in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(rowIndex) ?: continue
                    val col0 = formatter.formatCellValue(row.getCell(0)).trim()
                    val col1 = formatter.formatCellValue(row.getCell(1)).trim()
                    val col2 = formatter.formatCellValue(row.getCell(2)).trim()
                    val col3 = formatter.formatCellValue(row.getCell(3)).trim().ifEmpty { "عدد" }
                    val col4Str = formatter.formatCellValue(row.getCell(4)).trim().replace(",", ".")
                    val qty = col4Str.toDoubleOrNull() ?: 1.0

                    if (col0.isEmpty() && col1.isEmpty() && col2.isEmpty()) continue

                    result.add(
                        ExcelItemRow(
                            category = col0.ifEmpty { "عمومی" },
                            subType = col1.ifEmpty { col0 },
                            itemName = col2.ifEmpty { col1 },
                            unit = col3,
                            quantity = qty
                        )
                    )
                }
                result
            }
        }
    }
}
