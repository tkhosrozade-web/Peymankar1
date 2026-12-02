package com.example.electricapp

import android.content.Context
import android.net.Uri
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.WorkbookFactory

data class ExcelMaterialItem(
    val category: String, // نوع (مثلاً: ترانس 25 سه فاز، خط 1F، جرقه گیر)
    val itemName: String, // نام کالا / تجهیزات
    val quantity: Int,    // تعداد استاندارد
    val unit: String      // واحد (عدد، متر، ست و...)
)

object ExcelReader {
    fun readExcelFromUri(context: Context, uri: Uri): List<ExcelMaterialItem> {
        val resultList = mutableListOf<ExcelMaterialItem>()
        val formatter = DataFormatter()

        context.contentResolver.openInputStream(uri)?.use { inputStream ->
            val workbook = WorkbookFactory.create(inputStream)
            val sheet = workbook.getSheetAt(0)

            // ردیف اول (index 0) عنوان ستون‌هاست، از ردیف دوم شروع می‌کنیم
            for (rowIndex in 1..sheet.lastRowNum) {
                val row = sheet.getRow(rowIndex) ?: continue
                val category = formatter.formatCellValue(row.getCell(0)).trim()
                val itemName = formatter.formatCellValue(row.getCell(1)).trim()
                val qtyStr = formatter.formatCellValue(row.getCell(2)).trim()
                val unit = formatter.formatCellValue(row.getCell(3)).trim()

                if (category.isNotEmpty() && itemName.isNotEmpty()) {
                    val qty = qtyStr.toIntOrNull() ?: 1
                    resultList.add(
                        ExcelMaterialItem(
                            category = category,
                            itemName = itemName,
                            quantity = qty,
                            unit = unit.ifEmpty { "عدد" }
                        )
                    )
                }
            }
            workbook.close()
        }
        return resultList
    }
}
