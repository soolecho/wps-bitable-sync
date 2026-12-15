/**
 * 粘到「目标 WPS 智能表格」的 AirScript 编辑器里，保存后生成脚本令牌、复制 webhook 链接。
 *
 * 写法要点：
 *   1. 顶层直接执行，末尾用 return 返回结果；
 *   2. 批量写入用 Range.Value2 = 二维数组，比逐格赋值快很多；
 *   3. WPS 会把 Context 里的 sheet_name 改名成 active_sheet，所以读 argv.thisSheetName。
 *
 * argv 约定：
 *   { action: "list" }
 *       -> 返回当前文档的所有工作表名称 [{ name: "Sheet1" }, ...]
 *   { action: "columns", thisSheetName: "Sheet1", headerRow: 1 }
 *       -> 读取表头行，返回 [{ letter: "A", name: "订单号" }, ...]
 *   { action: "write", rows: [[...]], startCell: "A1", thisSheetName: "Sheet1",
 *     clear: true, columns: ["B", "D"], skipClearColumns: ["F"] }
 *       -> 未传 columns：从 startCell 起连续写入；
 *          传了 columns：按列字母分别写入（起始单元格只使用行号），跳过空列字母。
 *   { action: "formulas", columns: ["F"], row: 2 }
 *       -> 读取指定行上各公式列的公式，返回 { formulas: { F: "=..." } }
 *   { action: "fill", columns: ["F"], dataStartRow: 2, dataEndRow: 100,
 *     formulas: { F: "=..." }, trimBelow: true }
 *       -> 把公式列从第一条数据行向下填充到最后一条数据行。
 *   { action: "images", images: [{ cell: "F2", data: "data:image/png;base64,..." }] }
 *       -> 把图片插入指定单元格，返回 { inserted, failed }。
 */
var output = { success: false, error: "未通过 HTTP 调用（缺少 Context）" };

if (typeof Context !== "undefined" && Context.argv) {
  try {
    var argv = Context.argv;
    var action = argv.action || "write";
    var sheet = action === "list" ? null : getSheet(argv.thisSheetName);

    if (action === "list") {
      var sheetNames = [];
      var book = Application.ActiveWorkbook;
      if (book && book.Sheets) {
        for (var si = 1; si <= book.Sheets.Count; si++) {
          var item = sheetAt(book, si);
          var itemName = item && item.Name ? String(item.Name) : "";
          if (itemName) {
            sheetNames.push({ name: itemName });
          }
        }
      }
      output = { success: true, sheets: sheetNames };
    } else if (action === "columns") {
      var headerRow = parseInt(argv.headerRow, 10);
      if (!headerRow) {
        try {
          headerRow = sheet.UsedRange.Row;
        } catch (e) {
          headerRow = 1;
        }
      }
      if (!headerRow) {
        headerRow = 1;
      }
      output = {
        success: true,
        headerRow: headerRow,
        columns: readColumns(sheet, headerRow),
      };
    } else if (action === "formulas") {
      var formulaColumns = argv.columns || [];
      var formulaRow = parseInt(argv.row, 10) || 1;
      var formulaMap = {};
      for (var fi = 0; fi < formulaColumns.length; fi++) {
        var fcol = normalizeLetter(formulaColumns[fi]);
        if (!fcol) {
          continue;
        }
        var formulaText = readFormula(sheet, fcol + formulaRow);
        if (formulaText) {
          formulaMap[fcol] = formulaText;
        }
      }
      output = { success: true, formulas: formulaMap };
    } else if (action === "fill") {
      var fillColumns = argv.columns || [];
      var fillFormulas = argv.formulas || {};
      var dataStartRow = parseInt(argv.dataStartRow, 10);
      var dataEndRow = parseInt(argv.dataEndRow, 10);
      var filledColumns = [];

      if (!dataStartRow || !dataEndRow || dataEndRow < dataStartRow) {
        throw new Error(
          "公式填充范围无效：" + dataStartRow + "~" + dataEndRow
        );
      }

      for (var fi2 = 0; fi2 < fillColumns.length; fi2++) {
        var fillCol = normalizeLetter(fillColumns[fi2]);
        if (!fillCol) {
          continue;
        }
        var formula = fillFormulas[fillCol];
        if (!formula) {
          continue;
        }
        var firstAddress = fillCol + dataStartRow;
        try {
          sheet.Range(firstAddress).Formula = formula;
          if (dataEndRow > dataStartRow) {
            var destAddress = fillCol + dataStartRow + ":" + fillCol + dataEndRow;
            try {
              sheet.Range(destAddress).FillDown();
            } catch (eFill) {
              // 部分版本没有 FillDown，退回 AutoFill
              sheet.Range(firstAddress).AutoFill(sheet.Range(destAddress));
            }
          }
          filledColumns.push(fillCol);
        } catch (eCol) {
          throw new Error("公式列 " + fillCol + " 填充失败：" + eCol.message);
        }
      }

      // 清空旧数据时，把公式列在新数据下方的旧公式一并清掉
      if (argv.trimBelow && filledColumns.length) {
        var lastRow = dataEndRow;
        try {
          var used = sheet.UsedRange;
          lastRow = used.Row + used.Rows.Count - 1;
        } catch (eUsed) {}
        if (lastRow > dataEndRow) {
          for (var fi3 = 0; fi3 < filledColumns.length; fi3++) {
            try {
              sheet.Range(
                filledColumns[fi3] + (dataEndRow + 1) + ":" +
                filledColumns[fi3] + lastRow
              ).ClearContents();
            } catch (eClear) {}
          }
        }
      }

      output = { success: true, filled: filledColumns };
    } else if (action === "images") {
      var imageItems = argv.images || [];
      var insertedImages = 0;
      var failedImages = [];

      for (var ii = 0; ii < imageItems.length; ii++) {
        var imageItem = imageItems[ii] || {};
        var imageCell = String(imageItem.cell || "").replace(/\$/g, "");
        var imageData = String(imageItem.data || "");
        if (!imageCell || !imageData) {
          failedImages.push({
            cell: imageCell,
            error: "缺少单元格或图片数据",
          });
          continue;
        }
        try {
          sheet.Range(imageCell).InsertImage(imageData);
          insertedImages++;
        } catch (imageError) {
          failedImages.push({
            cell: imageCell,
            error: imageError.message,
          });
        }
      }

      output = {
        success: true,
        inserted: insertedImages,
        failed: failedImages,
      };
    } else {
      var rows = argv.rows || [];
      var startCell = String(argv.startCell || "A1").replace(/\$/g, "");
      var match = /^([A-Za-z]+)([0-9]+)$/.exec(startCell);

      if (!match) {
        throw new Error("startCell 格式不对：" + startCell);
      }

      var startCol = columnToNumber(match[1]);
      var startRow = parseInt(match[2], 10);

      // 目标列字母：空字符串表示该字段不写入
      var columnLetters = [];
      if (Array.isArray(argv.columns)) {
        for (var ci = 0; ci < argv.columns.length; ci++) {
          columnLetters.push(
            String(argv.columns[ci] || "")
              .replace(/\$/g, "")
              .replace(/[^A-Za-z]/g, "")
              .toUpperCase()
          );
        }
      }

      var maxCols = 0;
      for (var i = 0; i < rows.length; i++) {
        if (rows[i] && rows[i].length > maxCols) {
          maxCols = rows[i].length;
        }
      }

      if (columnLetters.length && columnLetters.length !== maxCols) {
        throw new Error(
          "目标列数量(" + columnLetters.length + ")与数据列数(" + maxCols + ")不一致"
        );
      }

      if (argv.clear) {
        if (columnLetters.length) {
          for (var cc = 0; cc < columnLetters.length; cc++) {
            if (columnLetters[cc]) {
              clearColumnFrom(sheet, columnLetters[cc], startRow);
            }
          }
        } else {
          var skipClear = [];
          if (Array.isArray(argv.skipClearColumns)) {
            for (var sk = 0; sk < argv.skipClearColumns.length; sk++) {
              var skipLetter = normalizeLetter(argv.skipClearColumns[sk]);
              if (skipLetter) {
                skipClear.push(skipLetter);
              }
            }
          }
          clearFrom(sheet, startRow, startCol, skipClear);
        }
      }

      if (rows.length > 0 && maxCols > 0) {
        if (columnLetters.length) {
          for (var c = 0; c < columnLetters.length; c++) {
            var letter = columnLetters[c];
            if (!letter) {
              continue;
            }
            var columnValues = [];
            for (var r = 0; r < rows.length; r++) {
              var value = rows[r][c];
              columnValues.push([
                value === undefined || value === null ? "" : value,
              ]);
            }
            var columnAddress =
              letter + startRow + ":" + letter + (startRow + rows.length - 1);
            sheet.Range(columnAddress).Value2 = columnValues;
          }
          output = {
            success: true,
            mode: "columns",
            written: rows.length,
            columns: columnLetters,
          };
        } else {
          var endCol = columnToLetter(startCol + maxCols - 1);
          var endRow = startRow + rows.length - 1;
          var address = startCell + ":" + endCol + endRow;
          sheet.Range(address).Value2 = rows;
          output = {
            success: true,
            written: rows.length,
            columns: maxCols,
            range: address,
          };
        }
      } else {
        output = { success: true, written: 0, message: "没有可写入的数据" };
      }
    }
  } catch (error) {
    output = { success: false, error: error.message };
  }
}

return output;

function readColumns(sheet, headerRow) {
  var firstCol = 1;
  var lastCol = 0;
  try {
    var used = sheet.UsedRange;
    firstCol = used.Column || 1;
    lastCol = firstCol + used.Columns.Count - 1;
  } catch (e) {
    lastCol = 0;
  }
  if (!lastCol) {
    lastCol = 26;
  }

  var values = sheet.Range(
    columnToLetter(firstCol) + headerRow + ":" + columnToLetter(lastCol) + headerRow
  ).Value2;

  var row = values;
  if (Array.isArray(row) && row.length === 1 && Array.isArray(row[0])) {
    row = row[0];
  }
  if (!row || typeof row.length !== "number") {
    return [];
  }

  var list = [];
  for (var i = 0; i < row.length; i++) {
    var text = row[i] === null || row[i] === undefined ? "" : String(row[i]).trim();
    list.push({ letter: columnToLetter(firstCol + i), name: text });
  }
  // 去掉右侧连续的空表头
  while (list.length && !list[list.length - 1].name) {
    list.pop();
  }
  return list;
}

function getSheet(sheetName) {
  if (!sheetName) {
    return Application.ActiveSheet;
  }
  var workbook = Application.ActiveWorkbook;
  if (workbook && workbook.Sheets) {
    for (var i = 1; i <= workbook.Sheets.Count; i++) {
      var sheet = sheetAt(workbook, i);
      if (sheet.Name === sheetName) {
        return sheet;
      }
    }
    for (var j = 1; j <= workbook.Sheets.Count; j++) {
      var fuzzy = sheetAt(workbook, j);
      if (fuzzy.Name.indexOf(sheetName) >= 0) {
        return fuzzy;
      }
    }
  }
  throw new Error("找不到工作表：" + sheetName);
}

function sheetAt(workbook, index) {
  try {
    return workbook.Sheets(index);
  } catch (e) {}
  return workbook.Sheets.Item(index);
}

function clearFrom(sheet, startRow, startCol, skipColumns) {
  var used;
  try {
    used = sheet.UsedRange;
  } catch (e) {
    return;
  }
  var lastRow = used.Row + used.Rows.Count - 1;
  var lastCol = used.Column + used.Columns.Count - 1;
  if (lastRow < startRow || lastCol < startCol) {
    return;
  }

  var skip = skipColumns || [];
  if (!skip.length) {
    var address =
      columnToLetter(startCol) + startRow + ":" + columnToLetter(lastCol) + lastRow;
    try {
      sheet.Range(address).ClearContents();
      return;
    } catch (e) {
      // 合并单元格下 ClearContents 可能失败，退回逐格清空
      for (var r = startRow; r <= lastRow; r++) {
        for (var c = startCol; c <= lastCol; c++) {
          sheet.Cells.Item(r, c).Value2 = "";
        }
      }
      return;
    }
  }

  // 有需要保留的列（如公式列）时逐列清空，跳过这些列
  for (var c2 = startCol; c2 <= lastCol; c2++) {
    var letter = columnToLetter(c2);
    if (skip.indexOf(letter) >= 0) {
      continue;
    }
    try {
      sheet.Range(letter + startRow + ":" + letter + lastRow).ClearContents();
    } catch (e2) {
      for (var r2 = startRow; r2 <= lastRow; r2++) {
        try {
          sheet.Cells.Item(r2, c2).Value2 = "";
        } catch (e3) {}
      }
    }
  }
}

function clearColumnFrom(sheet, letter, startRow) {
  var lastRow = 0;
  try {
    var used = sheet.UsedRange;
    lastRow = used.Row + used.Rows.Count - 1;
  } catch (e) {
    return;
  }
  if (lastRow < startRow) {
    return;
  }

  var address = letter + startRow + ":" + letter + lastRow;
  try {
    sheet.Range(address).ClearContents();
  } catch (e) {
    var column = columnToNumber(letter);
    for (var r = startRow; r <= lastRow; r++) {
      try {
        sheet.Cells.Item(r, column).Value2 = "";
      } catch (e2) {}
    }
  }
}

function normalizeLetter(value) {
  return String(value || "")
    .replace(/\$/g, "")
    .replace(/[^A-Za-z]/g, "")
    .toUpperCase();
}

function readFormula(sheet, address) {
  var text = "";
  try {
    text = sheet.Range(address).Formula;
  } catch (e) {}
  if (text === null || text === undefined) {
    return "";
  }
  text = String(text);
  if (!text || text.indexOf("=") !== 0) {
    return "";
  }
  return text;
}

function columnToNumber(letters) {
  var value = 0;
  var text = letters.toUpperCase();
  for (var i = 0; i < text.length; i++) {
    value = value * 26 + (text.charCodeAt(i) - 64);
  }
  return value;
}

function columnToLetter(number) {
  var letters = "";
  var num = number;
  while (num > 0) {
    var remainder = (num - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    num = Math.floor((num - 1) / 26);
  }
  return letters;
}
