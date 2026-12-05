/**
 * 粘到「源多维表格」的 AirScript 编辑器里，保存后生成脚本令牌、复制 webhook 链接。
 *
 * 写法要点（来自 soolecho/wps_airscript2.0_online_tool 的验证）：
 *   1. 不要写 function main() 然后不调用；
 *   2. 顶层直接执行，末尾用 return 返回结果（平台会把脚本包在函数里执行）；
 *   3. WPS 会把 Context 里的 sheet_name 改名成 active_sheet，所以自定义表名走 argv.thisSheetName。
 *
 * argv 约定：
 *   { action: "list" }
 *   { action: "pull", sheetId, pageSize, offset, viewId }
 */
var output = { success: false, error: "未通过 HTTP 调用（缺少 Context）" };

if (typeof Context !== "undefined" && Context.argv) {
  try {
    var argv = Context.argv;
    var action = argv.action || "pull";

    if (action === "list") {
      var raw = Application.Sheet.GetSheets();
      var sheets = toList(raw);
      var list = [];
      for (var i = 0; i < sheets.length; i++) {
        var sheetId = pick(sheets[i], ["id", "sheetId", "sheet_id", "SheetId"]);
        var sheetName = pick(sheets[i], ["name", "title", "sheetName", "Name"]);
        if (sheetId === undefined || sheetId === null || sheetId === "") {
          continue;
        }
        list.push({
          id: sheetId,
          name: sheetName || String(sheetId),
          fields: readFieldNames(sheetId),
        });
      }
      if (!list.length) {
        output = {
          success: false,
          error:
            "Application.Sheet.GetSheets() 没有返回数据表，请确认脚本属于多维表格且已保存最新版本",
        };
      } else {
        output = { success: true, sheets: list };
      }
    } else if (
      action === "write" ||
      action === "columns" ||
      action === "formulas" ||
      action === "fill"
    ) {
      output = {
        success: false,
        error: "这是源读取脚本，请检查源/目标 Webhook 是否填反",
      };
    } else {
      var sheetId = argv.sheetId;
      if (sheetId === undefined || sheetId === null || sheetId === "") {
        sheetId = Application.ActiveSheet && Application.ActiveSheet.id;
      }

      var start = argv.offset ? String(argv.offset) : "";
      var size = parseInt(argv.pageSize, 10) || 200;
      if (size > 1000) {
        size = 1000;
      }

      var options = { SheetId: sheetId, PageSize: size };
      if (start) {
        options.Offset = start;
      }
      if (argv.viewId) {
        options.ViewId = argv.viewId;
      }

      var response = Application.Record.GetRecords(options);
      var page = toList(response);

      // 接口默认每页 100 条，必须把 offset 透传给下一次请求
      var nextOffset = "";
      if (response && typeof response === "object") {
        nextOffset =
          pick(response, ["offset", "Offset", "nextOffset", "NextOffset"]) || "";
        if (!nextOffset && response.detail && typeof response.detail === "object") {
          nextOffset = pick(response.detail, ["offset", "Offset"]) || "";
        }
        if (!nextOffset && response.data && typeof response.data === "object") {
          nextOffset = pick(response.data, ["offset", "Offset"]) || "";
        }
      }
      if (!nextOffset && page.length >= size) {
        // 个别版本不返回 offset 时按页大小推算
        nextOffset = String((parseInt(start, 10) || 0) + page.length);
      }

      output = {
        success: true,
        records: page,
        offset: nextOffset || null,
        fields: start ? [] : readFieldNames(sheetId),
      };
    }
  } catch (error) {
    output = { success: false, error: error.message };
  }
}

return output;

function pick(obj, names) {
  if (!obj || typeof obj !== "object") {
    return undefined;
  }
  for (var i = 0; i < names.length; i++) {
    var value = obj[names[i]];
    if (value !== undefined && value !== null && value !== "") {
      return value;
    }
  }
  return undefined;
}

function toList(value, depth) {
  depth = depth || 0;
  if (Array.isArray(value)) {
    return value;
  }
  if (!value || typeof value !== "object" || depth > 2) {
    return [];
  }
  var keys = [
    "sheets", "Sheets", "data", "Data", "list", "List",
    "result", "Result", "records", "Records", "fields", "Fields",
  ];
  for (var i = 0; i < keys.length; i++) {
    var found = toList(value[keys[i]], depth + 1);
    if (found.length) {
      return found;
    }
  }
  return [];
}

function readFieldNames(sheetId) {
  var names = [];
  try {
    var meta = Application.Field.GetFields({ SheetId: sheetId });
    var list = toList(meta);
    for (var i = 0; i < list.length; i++) {
      var name = pick(list[i], ["name", "title", "fieldName", "Name"]);
      if (name !== undefined && name !== null && String(name).trim()) {
        names.push(String(name));
      }
    }
  } catch (e) {
    // 取字段失败不影响取数
  }
  return names;
}
