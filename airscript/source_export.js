/**
 * 粘到「源多维表格」的 AirScript 编辑器里，保存后生成脚本令牌、复制 webhook 链接。
 *
 * 写法要点（来自 soolecho/wps_airscript2.0_online_tool 的验证）：
 *   1. 不要写 function main() 然后不调用；
 *   2. 顶层直接执行，脚本最后一个表达式就是返回值；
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
      var sheets = Array.isArray(raw) ? raw : raw.sheets || raw.Sheets || [];
      var list = [];
      for (var i = 0; i < sheets.length; i++) {
        list.push({
          id: sheets[i].id,
          name: sheets[i].name,
          fields: readFieldNames(sheets[i].id),
        });
      }
      output = { success: true, sheets: list };
    } else {
      var sheetId = argv.sheetId;
      if (sheetId === undefined || sheetId === null || sheetId === "") {
        sheetId = Application.ActiveSheet && Application.ActiveSheet.id;
      }

      var options = { SheetId: sheetId };
      if (argv.viewId) {
        options.ViewId = argv.viewId;
      }

      var response = Application.Record.GetRecords(options);
      var all = Array.isArray(response)
        ? response
        : response.records || response.Records || [];

      // 脚本内分页，避免不同版本对 Offset 支持不一致导致漏数据
      var start = argv.offset ? parseInt(argv.offset, 10) : 0;
      var size = parseInt(argv.pageSize, 10) || 200;
      var page = all.slice(start, start + size);

      output = {
        success: true,
        records: page,
        offset: start + size < all.length ? String(start + size) : null,
        total: all.length,
        fields: readFieldNames(sheetId),
      };
    }
  } catch (error) {
    output = { success: false, error: error.message };
  }
}

[output];

function readFieldNames(sheetId) {
  var names = [];
  try {
    var meta = Application.Field.GetFields({ SheetId: sheetId });
    var list = Array.isArray(meta) ? meta : meta.fields || meta.Fields || [];
    for (var i = 0; i < list.length; i++) {
      names.push(list[i].name);
    }
  } catch (e) {
    // 取字段失败不影响取数
  }
  return names;
}
