import Microsoft.Office.Interop.Excel.ApplicationClass
import Microsoft.Office.Interop.Excel.Worksheet

fun getPI(iteration: Int = 10000): Double = ApplicationClass().use {
    Workbooks.Add(System.Type.Missing).use {
        val sheet = ActiveSheet as Worksheet

        sheet.evaluateRange("A1:B$iteration").Formula = "=RAND()"
        sheet.evaluateRange("C1:C$iteration").FormulaR1C1 =
            "=RC[-2]^2+RC[-1]^2"

        val cell = sheet.evaluateRange("C${iteration + 1}")
        cell.Formula = "=COUNTIF(C1:C$iteration,\"<1\")/$iteration*4"
        sheet.Calculate()
        cell.Value2 as Double
    }
}

fun main() {
    println("PI = ${getPI()}")
}
