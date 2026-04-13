using ExcelAddInData.Service.Dtos;
using Microsoft.Office.Tools.Ribbon;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAddInData
{
    public partial class MasterDataRibbon
    {
        private string selectedDomain = string.Empty;
        private void MasterDataRibbon_Load(object sender, RibbonUIEventArgs e)
        {

        }

        private async void import_Click(object sender, RibbonControlEventArgs e)
        {
            string selectedLabel = Data.SelectedItem?.Label;

            if (string.IsNullOrEmpty(selectedLabel) || !_domainRegistry.ContainsKey(selectedLabel))
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng chọn nghiệp vụ trước khi Import!");
                return;
            }

            var config = _domainRegistry[selectedLabel];

            try
            {
                MethodInfo method = typeof(MasterDataRibbon).GetMethod(nameof(ImportGenericAsync),
                    BindingFlags.NonPublic | BindingFlags.Instance);

                MethodInfo genericMethod = method.MakeGenericMethod(config.DtoType);

                await (Task)genericMethod.Invoke(this, new object[] { config.ApiPath });
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show($"Lỗi Import: {ex.InnerException?.Message ?? ex.Message}");
            }
        }
        private async Task ImportGenericAsync<TDto>(string apiRelativePath) where TDto : class, new()
        {
            var app = Globals.ThisAddIn.Application;
            var sheet = app.ActiveSheet as Excel.Worksheet;
            if (sheet == null) return;

            app.ScreenUpdating = false;
            try
            {
                Excel.Range usedRange = sheet.UsedRange;
                int totalRows = usedRange?.Rows.Count ?? 0;
                int totalCols = usedRange?.Columns.Count ?? 0;

                if (totalRows < 2)
                {
                    System.Windows.Forms.MessageBox.Show("Bảng tính không có dữ liệu.");
                    return;
                }

                object[,] allValues = usedRange.Value2 as object[,];
                if (allValues == null) return;

                var excelHeaderMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int c = 1; c <= totalCols; c++)
                {
                    string headerName = allValues[1, c]?.ToString()?.Trim();
                    if (!string.IsNullOrEmpty(headerName)) excelHeaderMap[headerName] = c;
                }

                var propertyToHeaderMap = GetPropertyToExcelHeaderMap<TDto>();
                var dtos = new List<TDto>();
                var dtoRowIndices = new List<int>();
                var rowFieldErrors = new List<Dictionary<string, string>>();

                for (int r = 2; r <= totalRows; r++)
                {
                    var dto = new TDto();
                    bool hasRowData = false;
                    var fieldErrors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                    foreach (var entry in propertyToHeaderMap)
                    {
                        if (excelHeaderMap.TryGetValue(entry.Value, out int colIdx))
                        {
                            object cellValue = null;
                            try { cellValue = allValues[r, colIdx]; } catch { cellValue = null; }

                            if (cellValue != null && !string.IsNullOrWhiteSpace(cellValue.ToString()))
                            {
                                hasRowData = true;
                                string parseError;
                                SafeSetProperty(dto, entry.Key, cellValue, out parseError);
                                if (!string.IsNullOrEmpty(parseError))
                                {
                                    fieldErrors[entry.Key.Name] = parseError;
                                }
                            }
                        }
                    }

                    if (hasRowData)
                    {
                        dtos.Add(dto);
                        dtoRowIndices.Add(r);
                        rowFieldErrors.Add(fieldErrors);
                    }
                }

                if (dtos.Count > 0)
                {
                    await PostToApi(apiRelativePath, dtos, propertyToHeaderMap, excelHeaderMap, dtoRowIndices, rowFieldErrors);
                }
            }
            finally
            {
                app.ScreenUpdating = true;
            }
        }
        private Dictionary<PropertyInfo, string> GetPropertyToExcelHeaderMap<T>()
        {
            var map = new Dictionary<PropertyInfo, string>();

            var props = typeof(T).GetProperties();

            foreach (var p in props)
            {
                var attr = p.GetCustomAttributes(typeof(ExcelColumnAttribute), true)
                            .FirstOrDefault() as ExcelColumnAttribute;

                if (attr != null && !string.IsNullOrEmpty(attr.Name))
                {
                    map[p] = attr.Name;
                }
                else
                {
                    if (p.Name != "ImportError")
                    {
                        map[p] = p.Name;
                    }
                }
            }

            return map;
        }
        private async Task PostToApi<T>(string apiPath, List<T> data, Dictionary<PropertyInfo, string> propMap, Dictionary<string, int> headerMap, List<int> dtoRowIndices, List<Dictionary<string, string>> rowFieldErrors)
        {
            Newtonsoft.Json.Linq.JToken serverErrorData = null;

            using (var client = new HttpClient())
            {
                client.BaseAddress = new Uri("http://localhost:5167/");
                string json = JsonConvert.SerializeObject(data);
                var content = new StringContent(json, Encoding.UTF8, "application/json");

                try
                {
                    var response = await client.PostAsync(apiPath, content);
                    string resultRaw = await response.Content.ReadAsStringAsync();

                    if (response.IsSuccessStatusCode)
                    {
                        if (!rowFieldErrors.Any(d => d.Any()))
                        {
                            System.Windows.Forms.MessageBox.Show("Thành công!");
                            return;
                        }
                    }
                    else
                    {
                        var token = Newtonsoft.Json.Linq.JToken.Parse(resultRaw);
                        serverErrorData = token["data"] ?? token["errors"] ?? token;
                    }
                }
                catch (Exception ex)
                {
                    System.Windows.Forms.MessageBox.Show($"Lỗi kết nối Server: {ex.Message}");
                }
            }

            var combinedErrors = new Newtonsoft.Json.Linq.JArray();
            var serverItems = serverErrorData as Newtonsoft.Json.Linq.JArray;

            for (int i = 0; i < dtoRowIndices.Count; i++)
            {
                var rowJson = new Newtonsoft.Json.Linq.JObject();

                var localDict = rowFieldErrors[i];
                string localMsg = localDict.Any() ? string.Join(" | ", localDict.Values) : "";
                List<string> localFields = localDict.Keys.ToList();

                string serverMsg = "";
                List<string> serverFields = new List<string>();
                if (serverItems != null && i < serverItems.Count)
                {
                    var sObj = serverItems[i] as Newtonsoft.Json.Linq.JObject;
                    serverMsg = sObj?.GetValue("ImportError", StringComparison.OrdinalIgnoreCase)?.ToString() ?? "";
                    var sFields = sObj?.GetValue("ErrorFields", StringComparison.OrdinalIgnoreCase);
                    serverFields = sFields?.ToObject<List<string>>() ?? new List<string>();
                }

                rowJson["ImportError"] = string.Join(" | ", new[] { localMsg, serverMsg }.Where(s => !string.IsNullOrEmpty(s)));
                
                rowJson["ErrorFields"] = Newtonsoft.Json.Linq.JArray.FromObject(localFields.Union(serverFields).ToList());

                combinedErrors.Add(rowJson);
            }

            HighlightErrorsOnExcel(combinedErrors, propMap, headerMap, dtoRowIndices);

            System.Windows.Forms.MessageBox.Show("Đã kiểm tra xong. Vui lòng xem các ô màu đỏ và cột lỗi.");
        }

        private void HighlightErrorsOnExcel(Newtonsoft.Json.Linq.JToken errorData, Dictionary<PropertyInfo, string> propMap, Dictionary<string, int> headerMap, List<int> dtoRowIndices)
        {
            var app = Globals.ThisAddIn.Application;
            var sheet = app.ActiveSheet as Excel.Worksheet;
            if (sheet == null) return;

            app.ScreenUpdating = false;
            Excel.Range usedRange = sheet.UsedRange;
            int lastRow = usedRange?.Rows.Count ?? 1;
            int lastCol = usedRange?.Columns.Count ?? 1;

            int errorColIdx = -1;
            var errorProp = propMap.Keys.FirstOrDefault(p => p.Name == "ImportError");

            if (errorProp != null && propMap.TryGetValue(errorProp, out string mappedHeaderName))
            {
                if (headerMap.TryGetValue(mappedHeaderName, out int idx))
                {
                    errorColIdx = idx;
                }
            }

            if (errorColIdx == -1)
            {
                if (headerMap.TryGetValue("Error", out int idx1)) errorColIdx = idx1;
                else if (headerMap.TryGetValue("ImportError", out int idx2)) errorColIdx = idx2;
                else
                {
                    errorColIdx = lastCol + 1;
                    sheet.Cells[1, errorColIdx].Value2 = "Thong bao loi";
                }
            }

            if (lastRow >= 2)
            {
                Excel.Range dataRegion = sheet.Range[sheet.Cells[2, 1], sheet.Cells[lastRow, Math.Max(lastCol, errorColIdx)]];
                dataRegion.Interior.ColorIndex = 0;
                dataRegion.Font.ColorIndex = 0;

                Excel.Range errorColRange = sheet.Range[sheet.Cells[2, errorColIdx], sheet.Cells[lastRow, errorColIdx]];
                errorColRange.ClearContents();

                Marshal.ReleaseComObject(errorColRange);
                Marshal.ReleaseComObject(dataRegion);
            }

            var items = errorData is Newtonsoft.Json.Linq.JArray jArr ? jArr.Children().ToList() : new List<Newtonsoft.Json.Linq.JToken> { errorData };

            for (int i = 0; i < items.Count; i++)
            {
                int actualRow = dtoRowIndices[i];
                var jObj = items[i] as Newtonsoft.Json.Linq.JObject;
                if (jObj == null) continue;

                string msg = jObj.GetValue("ImportError", StringComparison.OrdinalIgnoreCase)?.ToString();
                var fieldsToken = jObj.GetValue("ErrorFields", StringComparison.OrdinalIgnoreCase);
                var fields = fieldsToken?.ToObject<List<string>>() ?? new List<string>();


                if (string.IsNullOrEmpty(msg) && fields.Count == 0) continue;

                foreach (var fieldName in fields)
                {
                    int targetCol = -1;
                    var targetProp = propMap.Keys.FirstOrDefault(p => p.Name.Equals(fieldName, StringComparison.OrdinalIgnoreCase));

                    if (targetProp != null && propMap.TryGetValue(targetProp, out string h) && headerMap.TryGetValue(h, out int c))
                        targetCol = c;
                    else if (headerMap.TryGetValue(fieldName, out int c2))
                        targetCol = c2;

                    if (targetCol > 0)
                    {
                        Excel.Range cell = sheet.Cells[actualRow, targetCol];
                        cell.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red);
                        cell.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
                        Marshal.ReleaseComObject(cell);
                    }
                }

                Excel.Range errCell = sheet.Cells[actualRow, errorColIdx];
                errCell.Value2 = msg;
                errCell.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.MistyRose);
                errCell.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red);
                Marshal.ReleaseComObject(errCell);
            }

            if (usedRange != null) Marshal.ReleaseComObject(usedRange);
            app.ScreenUpdating = true;
            
        }

        private bool SafeSetProperty(object obj, PropertyInfo prop, object value, out string error)
        {
            error = null;
            if (value == null || string.IsNullOrWhiteSpace(value.ToString())) return true;

            try
            {
                Type targetType = Nullable.GetUnderlyingType(prop.PropertyType) ?? prop.PropertyType;
                object convertedValue = null;

                if (targetType == typeof(DateTime))
                {
                    DateTime dtResult;
                    bool isParsed = false;

                    if (value is double d)
                    {
                        dtResult = DateTime.FromOADate(d);
                        isParsed = true;
                    }
                    else
                    {
                        string dateStr = value.ToString().Trim();
                        string[] formats = { "dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "yyyy-MM-dd", "dd-MM-yyyy" };

                        if (DateTime.TryParseExact(dateStr, formats, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out dtResult))
                        {
                            isParsed = true;
                        }
                        else if (DateTime.TryParse(dateStr, out dtResult))
                        {
                            isParsed = true;
                        }
                    }

                    if (isParsed)
                    {
                        if (dtResult.Year > 2026)
                        {
                            error = "Năm không được vượt quá 2026.";
                            return false;
                        }

                        if (dtResult.Year < 1900)
                        {
                            error = "Năm không hợp lệ (quá nhỏ).";
                            return false;
                        }

                        convertedValue = dtResult;
                    }
                    else
                    {
                        error = "Ngày không tồn tại hoặc sai định dạng (dd/MM/yyyy).";
                        return false;
                    }
                }
                else if (targetType == typeof(bool))
                {
                    string s = value.ToString().ToLower().Trim();
                    convertedValue = (s == "true" || s == "1" || s == "yes" || s == "active" || s == "x");
                }
                else if (IsNumericType(targetType))
                {
                    string numStr = value.ToString().Replace(",", "").Trim();
                    convertedValue = Convert.ChangeType(numStr, targetType);
                }
                else
                {
                    convertedValue = Convert.ChangeType(value, targetType);
                }

                prop.SetValue(obj, convertedValue);
                return true;
            }
            catch
            {
                error = $"Không thể xử lý giá trị cho trường {prop.Name}";
                return false;
            }
        }

        private bool IsNumericType(Type type)
        {
            switch (Type.GetTypeCode(type))
            {
                case TypeCode.Byte:
                case TypeCode.SByte:
                case TypeCode.UInt16:
                case TypeCode.UInt32:
                case TypeCode.UInt64:
                case TypeCode.Int16:
                case TypeCode.Int32:
                case TypeCode.Int64:
                case TypeCode.Decimal:
                case TypeCode.Double:
                case TypeCode.Single:
                    return true;
                default:
                    return false;
            }
        }

        private async void export_Click(object sender, RibbonControlEventArgs e)
        {
            string selectedLabel = Data.SelectedItem?.Label;

            if (string.IsNullOrEmpty(selectedLabel) || !_domainRegistry.ContainsKey(selectedLabel))
            {
                System.Windows.Forms.MessageBox.Show("Vui lòng chọn nghiệp vụ hợp lệ!");
                return;
            }

            var config = _domainRegistry[selectedLabel];

            try
            {
                MethodInfo method = typeof(MasterDataRibbon).GetMethod(nameof(ExportGenericAsync),
                    BindingFlags.NonPublic | BindingFlags.Instance);

                MethodInfo genericMethod = method.MakeGenericMethod(config.DtoType);

                await (Task)genericMethod.Invoke(this, new object[] { config.ApiPath });
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show($"Lỗi thực thi: {ex.InnerException?.Message ?? ex.Message}");
            }
        }
        private readonly Dictionary<string, (Type DtoType, string ApiPath)> _domainRegistry =
            new Dictionary<string, (Type, string)>
        {
            { "Customer", (typeof(CustomerDtos), "api/customer/bulk") },
            { "Port", (typeof(PortDtos), "api/port/bulk") },
    
        };

        private async void Data_SelectionChanged(object sender, RibbonControlEventArgs e)
        {
            string selectedLabel = Data.SelectedItem?.Label;
            if (string.IsNullOrEmpty(selectedLabel)) return;
            ResetAllErrorsOnSheet();

            selectedDomain = selectedLabel;

            try
            {
                switch (selectedLabel)
                {
                    case "Customer":
                        await ExportGenericAsync<CustomerDtos>("api/customer/customer");
                        break;
                    case "Port":
                        await ExportGenericAsync<PortDtos>("api/port/port");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show($"Không thể tạo mẫu cho {selectedLabel}: {ex.Message}");
            }
        }
        private async Task ExportGenericAsync<TDto>(string apiRelativePath) where TDto : class, new()
        {
            var app = Globals.ThisAddIn.Application;
            if (!(app.ActiveSheet is Excel.Worksheet sheet)) return;

            List<TDto> dataList = new List<TDto>();

            using (var client = new HttpClient())
            {
                client.BaseAddress = new Uri("http://localhost:5167/");

                try
                {
                    var resp = await client.GetAsync(apiRelativePath);
                    if (resp.IsSuccessStatusCode)
                    {
                        var json = await resp.Content.ReadAsStringAsync();
                        dataList = JsonConvert.DeserializeObject<List<TDto>>(json) ?? new List<TDto>();
                    }
                    else
                    {
                        System.Diagnostics.Debug.WriteLine("API trả về lỗi hoặc không có dữ liệu, tạo mẫu trắng.");
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"Lỗi kết nối API: {ex.Message}");
                }

                app.ScreenUpdating = false;
                app.Calculation = Excel.XlCalculation.xlCalculationManual;

                try
                {
                    sheet.Cells.ClearContents();

                    var props = typeof(TDto).GetProperties();
                    var headerMap = GetHeaderToPropertyMap<TDto>();

                    if (headerMap.Count == 0)
                    {
                        foreach (var p in props) headerMap[p.Name] = p.Name;
                    }

                    int colIdx = 1;
                    int errorColIdx = -1;
                    var activeProps = new List<PropertyInfo>();
                    foreach (var kv in headerMap)
                    {
                        Excel.Range headerCell = sheet.Cells[1, colIdx];
                        headerCell.Value2 = kv.Key;

                        var pInfo = props.FirstOrDefault(p => p.Name == kv.Value);
                        activeProps.Add(pInfo);

                        if (kv.Value.Equals("ImportError", StringComparison.OrdinalIgnoreCase) ||
                            kv.Key.Contains("lỗi") || kv.Key.Contains("Error"))
                        {
                            errorColIdx = colIdx;

                            headerCell.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.DarkRed);
                            headerCell.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);

                            Excel.Range colRange = sheet.Columns[colIdx];
                            colRange.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Red);
                            Marshal.ReleaseComObject(colRange);
                        }


                        if (pInfo != null)
                        {
                            Type underlyingType = Nullable.GetUnderlyingType(pInfo.PropertyType) ?? pInfo.PropertyType;
                            var underlying = Nullable.GetUnderlyingType(pInfo.PropertyType) ?? pInfo.PropertyType;
                            if (underlyingType == typeof(DateTime)){
                                Excel.Range colRange = sheet.Columns[colIdx];
                                colRange.NumberFormat = "dd/mm/yyyy";
                                Marshal.ReleaseComObject(colRange);
                            }
                            else if (underlyingType == typeof(decimal) || underlyingType == typeof(double) || underlyingType == typeof(float))
                            {
                                Excel.Range colRange = sheet.Columns[colIdx];
                                colRange.NumberFormat = "#,##0.00";
                                Marshal.ReleaseComObject(colRange);
                            }
                            else if (underlyingType == typeof(int) || underlyingType == typeof(long))
                            {
                                Excel.Range colRange = sheet.Columns[colIdx];
                                colRange.NumberFormat = "0";
                                Marshal.ReleaseComObject(colRange);
                            }
                        }
                        colIdx++;
                    }
                    if (dataList != null && dataList.Any())
                    {
                        object[,] values = new object[dataList.Count, activeProps.Count];
                        for (int r = 0; r < dataList.Count; r++)
                        {
                            for (int c = 0; c < activeProps.Count; c++)
                            {
                                var val = activeProps[c]?.GetValue(dataList[r]);
                                values[r, c] = val;
                            }
                        }

                        Excel.Range startCell = sheet.Cells[2, 1];
                        Excel.Range endCell = sheet.Cells[dataList.Count + 1, activeProps.Count];
                        sheet.Range[startCell, endCell].Value2 = values;

                        Marshal.ReleaseComObject(startCell);
                        Marshal.ReleaseComObject(endCell);
                    }

                    Excel.Range headerRange = sheet.Range[sheet.Cells[1, 1], sheet.Cells[1, colIdx - 1]];
                    headerRange.Font.Bold = true;
                    headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGray);
                    headerRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                    headerRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                    headerRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                    headerRange.RowHeight = 25;

                    sheet.Columns.AutoFit();
                    if (errorColIdx != -1)
                    {
                        Excel.Range errorColumn = sheet.Columns[errorColIdx];

                        errorColumn.AutoFit();

                        double currentWidth = (double)errorColumn.ColumnWidth;
                        if (currentWidth < 20) errorColumn.ColumnWidth = 20; 

                        if (currentWidth > 60)
                        {
                            errorColumn.ColumnWidth = 60;
                            errorColumn.WrapText = true;
                        }

                        Marshal.ReleaseComObject(errorColumn);
                    }
                    Marshal.ReleaseComObject(headerRange);
                }
                finally
                {
                    app.ScreenUpdating = true;
                    app.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
                    if (sheet != null) Marshal.ReleaseComObject(sheet);
                }
            }
        }
        private Dictionary<string, string> GetHeaderToPropertyMap<TDto>()
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var props = typeof(TDto).GetProperties();

            foreach (var p in props)
            {
                if (p.GetCustomAttributes(typeof(ExcelColumnAttribute), true)
                            .FirstOrDefault() is ExcelColumnAttribute attr && !string.IsNullOrEmpty(attr.Name))
                {
                    map[attr.Name] = p.Name;
                }
                else
                {
                    if (p.Name != "ImportError")
                    {
                        map[p.Name] = p.Name;
                    }
                }
            }

            return map;
        }

        private void ResetAllErrorsOnSheet()
        {
            var app = Globals.ThisAddIn.Application;
            var sheet = app.ActiveSheet as Excel.Worksheet;
            if (sheet == null) return;

            Excel.Range usedRange = sheet.UsedRange;
            if (usedRange == null) return;

            app.ScreenUpdating = false;
            try
            {
                int totalRows = usedRange.Rows.Count;
                int totalCols = usedRange.Columns.Count;

                if (totalRows >= 2)
                {
                    Excel.Range dataRegion = sheet.Range[sheet.Cells[2, 1], sheet.Cells[totalRows, totalCols]];
                    dataRegion.Interior.ColorIndex = 0;
                    dataRegion.Font.ColorIndex = 0;
                    Marshal.ReleaseComObject(dataRegion);
                }

                for (int c = 1; c <= totalCols; c++)
                {
                    string h = sheet.Cells[1, c].Value2?.ToString();
                    if (h == "Error" || h == "ImportError")
                    {
                        if (totalRows >= 2)
                        {
                            Excel.Range errCells = sheet.Range[sheet.Cells[2, c], sheet.Cells[totalRows, c]];
                            errCells.ClearContents();
                            Marshal.ReleaseComObject(errCells);
                        }
                    }
                }
            }
            finally { Marshal.ReleaseComObject(usedRange); app.ScreenUpdating = true; }
        }
    }
}
