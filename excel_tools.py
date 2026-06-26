"""
CeBianBridge Excel 数据处理工具。

包含：read_excel_as_json, read_csv_as_json, excel_query, excel_summary,
      json_to_xlsx, excel_transform, excel_dedup, excel_union, excel_join, data_pipeline

依赖：openpyxl, FastMCP
"""

import json
import csv as _csv_module
import re as _re_module
from pathlib import Path


def register_excel_tools(mcp, deps):
    """向 FastMCP 注册所有 Excel 工具。deps 必须包含:
    - check_readable    : (Path) -> (bool, str)  路径可读检查
    - check_writable    : (Path, must_not_exist) -> (bool, str)  路径可写检查
    - write_log         : (action, path, detail) -> None  写日志
    - check_confirm_phrase : (given, prefix, target) -> (bool, str)  确认语校验
    - check_path_safety : (Path, action, custom_roots) -> (bool, str)  安全检查
    - format_time       : (float) -> str  时间格式化
    - allowed_roots     : list[str]  路径白名单
    """
    check_readable = deps['check_readable']
    check_writable = deps.get('check_writable')
    write_log = deps['write_log']
    check_confirm_phrase = deps['check_confirm_phrase']
    check_path_safety = deps['check_path_safety']
    format_time = deps.get('format_time')
    allowed_roots = deps['allowed_roots']
    MAX_READ_SIZE = deps.get('MAX_READ_SIZE', 50 * 1024 * 1024)

    #  工具 6：read_excel_as_json（解析 Excel）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def read_excel_as_json(
        path: str,
        sheet_name: str | None = None,
    ) -> str:
        """
        读取本地 Excel 文件（.xlsx / .xlsm），将指定工作表的内容解析为 JSON。

        参数：
            path:       Excel 文件的绝对路径
            sheet_name: 可选，指定工作表名。不传则返回所有工作表。

        返回 JSON：{"sheets": {"Sheet1": [...], ...}, "sheet_names": ["Sheet1", ...]}
        每行数据以第一行为列名。
        """
        try:
            import openpyxl
        except ImportError:
            return json.dumps(
                {"error": "openpyxl 未安装，请运行: pip install openpyxl"},
                ensure_ascii=False,
            )

        abs_path = Path(path)
        ok, err = check_readable(abs_path)
        if not ok:
            return err

        ext = abs_path.suffix.lower()
        if ext not in (".xlsx", ".xlsm"):
            return json.dumps(
                {"error": f"不支持的文件格式: {ext}，仅支持 .xlsx / .xlsm"},
                ensure_ascii=False,
            )

        try:
            wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
        except Exception as e:
            return json.dumps({"error": f"无法打开 Excel 文件: {e}"}, ensure_ascii=False)

        try:
            target_sheets = [sheet_name] if sheet_name else wb.sheetnames
            result: dict[str, list] = {}
            for name in target_sheets:
                if name not in wb.sheetnames:
                    result[name] = []
                    continue
                ws = wb[name]
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    result[name] = []
                    continue
                headers = [str(h) if h is not None else f"Col{i}" for i, h in enumerate(rows[0])]
                data = []
                for row in rows[1:]:
                    item = {}
                    for i, val in enumerate(row):
                        key = headers[i] if i < len(headers) else f"Col{i}"
                        # 处理 openpyxl 返回的日期等类型
                        if isinstance(val, (int, float, str, bool, type(None))):
                            item[key] = val
                        else:
                            item[key] = str(val)
                    data.append(item)
                result[name] = data
            wb.close()
            return json.dumps(
                {"sheets": result, "sheet_names": wb.sheetnames},
                ensure_ascii=False,
                default=str,
            )
        except Exception as e:
            wb.close()
            return json.dumps({"error": f"解析 Excel 失败: {e}"}, ensure_ascii=False)


    # ══════════════════════════════════════════════════════════════════════
    #  工具 7：read_csv_as_json（解析 CSV）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def read_csv_as_json(
        path: str,
        encoding: str = "utf-8",
    ) -> str:
        """
        读取本地 CSV 文件，解析为 JSON。

        参数：
            path:     CSV 文件的绝对路径
            encoding: 文件编码，默认 utf-8

        返回 JSON：{"sheets": {"csv": [...]}, "sheet_names": ["csv"]}
        与 read_excel_as_json 返回格式保持一致。
        """
        import csv

        abs_path = Path(path)
        ok, err = check_readable(abs_path)
        if not ok:
            return err

        try:
            with abs_path.open("r", encoding=encoding, errors="replace", newline="") as f:
                reader = csv.reader(f)
                rows = list(reader)
        except UnicodeDecodeError as e:
            return json.dumps(
                {"error": f"编码错误，尝试用 encoding 参数指定正确编码: {e}"},
                ensure_ascii=False,
            )
        except Exception as e:
            return json.dumps({"error": f"读取 CSV 失败: {e}"}, ensure_ascii=False)

        if not rows:
            return json.dumps({"sheets": {"csv": []}, "sheet_names": ["csv"]}, ensure_ascii=False)

        headers = [str(h) if h else f"Col{i}" for i, h in enumerate(rows[0])]
        data = []
        for row in rows[1:]:
            if not any(row):  # 跳过全空行
                continue
            item = {}
            for i, val in enumerate(row):
                key = headers[i] if i < len(headers) else f"Col{i}"
                item[key] = val
            data.append(item)

        return json.dumps(
            {"sheets": {"csv": data}, "sheet_names": ["csv"]},
            ensure_ascii=False,
        )


    # ══════════════════════════════════════════════════════════════════════
    #  工具 8：excel_query（Excel 查询 + 分组聚合）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def excel_query(
        path: str,
        sheet: str | None = None,
        select: str | None = None,
        filter_col: str | None = None,
        filter_val: str | None = None,
        filter_like: str | None = None,
        filter_in: list[str] | None = None,
        filter_gt: str | None = None,
        filter_lt: str | None = None,
        filter_logic: str = "and",
        group_by: str | None = None,
        agg_col: str | None = None,
        agg_func: str = "count",
        limit: int = 50,
        offset: int = 0,
        distinct: str | None = None,
    ) -> str:
        """
        对 Excel 文件进行列提取、条件筛选、分组聚合、去重。

        参数 --- 基础 ---
            path:        Excel 文件路径（.xlsx / .xlsm）
            sheet:       工作表名，不传则用第一个 sheet

        参数 --- 筛选 ---
            select:      要返回的列，逗号分隔。不传返回全部列
            filter_col:  筛选条件列名
            filter_val:  筛选值（精确匹配），传 "null" 表示查询空值行
            filter_like: 筛选值（模糊包含），列值包含此字符串即命中
            filter_in:   筛选值列表（IN 查询），列值在列表中即命中
            filter_gt:   大于筛选: "列名:值" 如 "采购数量:100"
            filter_lt:   小于筛选: "列名:值" 如 "采购数量:100"
            filter_logic: 多条件逻辑 and（默认）| or

        参数 --- 分组聚合 ---
            group_by:    按某列分组计数，返回 {value, count}[] 按次数降序
            agg_col:     聚合列名（配合 group_by，统计数值）
            agg_func:    聚合函数: count（默认）、sum、avg、max、min

        参数 --- 分页/去重 ---
            limit:       返回行数上限，默认 50
            offset:      分页偏移，默认 0
            distinct:    对某列去重，仅返回该列 + 去重结果

        返回 JSON：
            普通模式:   {"sheet", "columns", "total", "returned", "rows"}
            distinct:   {"column", "total", "values"}
            group_by:   {"column", "total_unique", "total_rows", "top": [{value, count}, ...]}
            +agg:       每个 item 额外含 "agg" 字段
        """
        import re
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        abs_path = Path(path)
        ok, err = check_readable(abs_path)
        if not ok:
            return err

        ext = abs_path.suffix.lower()
        if ext not in (".xlsx", ".xlsm"):
            return json.dumps({"error": f"不支持的文件格式: {ext}"}, ensure_ascii=False)

        try:
            wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
        except Exception as e:
            return json.dumps({"error": f"无法打开文件: {e}"}, ensure_ascii=False)

        try:
            sheet_name = sheet or wb.sheetnames[0]
            if sheet_name not in wb.sheetnames:
                wb.close()
                return json.dumps(
                    {"error": f"工作表 '{sheet_name}' 不存在，可用: {wb.sheetnames}"},
                    ensure_ascii=False,
                )

            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                wb.close()
                return json.dumps({"sheet": sheet_name, "columns": [], "total": 0, "returned": 0, "rows": []}, ensure_ascii=False)

            headers = [str(h) if h is not None else f"Col{i}" for i, h in enumerate(rows[0])]
            header_index = {h: i for i, h in enumerate(headers)}

            # 转为 dict 列表
            data = []
            for row in rows[1:]:
                item = {}
                for i, val in enumerate(row):
                    key = headers[i] if i < len(headers) else f"Col{i}"
                    if val is None:
                        item[key] = None
                    elif isinstance(val, (int, float, bool)):
                        item[key] = val
                    else:
                        item[key] = str(val)
                data.append(item)

            # ── 辅助：解析 "列名:值" ──
            def _parse_kv(raw: str | None) -> tuple[str | None, str | None]:
                if not raw:
                    return None, None
                m = re.match(r"^(.+?):(.+)$", raw.strip())
                if m:
                    return m.group(1).strip(), m.group(2).strip()
                return None, None

            # ── 筛选 ──
            def _filter_row(d: dict) -> bool:
                """单行筛选判定，返回 True=保留。"""
                return True

            predicates = []

            # 精确匹配 / null / like / in
            if filter_col and filter_col in header_index:
                if filter_in is not None:
                    filter_in_set = set(filter_in)
                    predicates.append(lambda d, s=filter_in_set, c=filter_col: d.get(c) is not None and str(d[c]) in s)
                elif filter_like is not None:
                    predicates.append(lambda d, kw=filter_like, c=filter_col: d.get(c) is not None and kw in str(d[c]))
                elif filter_val is not None:
                    if filter_val == "null":
                        predicates.append(lambda d, c=filter_col: d.get(c) is None)
                    else:
                        predicates.append(lambda d, v=filter_val, c=filter_col: d.get(c) is not None and str(d[c]) == v)
            elif filter_col and filter_col not in header_index:
                wb.close()
                return json.dumps(
                    {"error": f"筛选列 '{filter_col}' 不存在，可用: {headers}"},
                    ensure_ascii=False,
                )

            # filter_gt / filter_lt
            for gt_lt in [(filter_gt, "gt"), (filter_lt, "lt")]:
                raw, op = gt_lt
                if not raw:
                    continue
                col_name, val_str = _parse_kv(raw)
                if not col_name or col_name not in header_index:
                    unknown_cols = []
                    if col_name:
                        unknown_cols.append(col_name)
                    wb.close()
                    return json.dumps(
                        {"error": f"筛选列 '{col_name}' 不存在，可用: {headers}"},
                        ensure_ascii=False,
                    )
                try:
                    num_val = float(val_str)
                except ValueError:
                    wb.close()
                    return json.dumps({"error": f"filter_{op} 值无法转为数字: {val_str}"}, ensure_ascii=False)
                if op == "gt":
                    predicates.append(lambda d, c=col_name, n=num_val: d.get(c) is not None and isinstance(d[c], (int, float)) and d[c] > n)
                else:
                    predicates.append(lambda d, c=col_name, n=num_val: d.get(c) is not None and isinstance(d[c], (int, float)) and d[c] < n)

            # 应用筛选
            if predicates:
                if filter_logic == "or":
                    data = [d for d in data if any(p(d) for p in predicates)]
                else:
                    data = [d for d in data if all(p(d) for p in predicates)]

            # ── 去重 ──
            if distinct:
                if distinct not in header_index:
                    wb.close()
                    return json.dumps(
                        {"error": f"去重列 '{distinct}' 不存在，可用: {headers}"},
                        ensure_ascii=False,
                    )
                seen = set()
                distinct_values = []
                for d in data:
                    v = d.get(distinct)
                    sv = f"__NULL__" if v is None else str(v)
                    if sv not in seen:
                        seen.add(sv)
                        distinct_values.append(v)
                wb.close()
                return json.dumps(
                    {"column": distinct, "total": len(distinct_values), "values": distinct_values},
                    ensure_ascii=False,
                    default=str,
                )

            # ── 分组聚合 ──
            if group_by:
                if group_by not in header_index:
                    wb.close()
                    return json.dumps(
                        {"error": f"分组列 '{group_by}' 不存在，可用: {headers}"},
                        ensure_ascii=False,
                    )

                has_agg = False
                if agg_col:
                    if agg_col not in header_index:
                        wb.close()
                        return json.dumps(
                            {"error": f"聚合列 '{agg_col}' 不存在，可用: {headers}"},
                            ensure_ascii=False,
                        )
                    has_agg = True

                # 分组计数
                groups: dict[str, list] = {}
                for d in data:
                    gv = d.get(group_by)
                    gk = str(gv) if gv is not None else "__NULL__"
                    groups.setdefault(gk, []).append(d)

                # 聚合计算
                top_items = []
                for gk, gds in groups.items():
                    item = {"value": gds[0].get(group_by), "count": len(gds)}
                    if has_agg:
                        vals = [d.get(agg_col) for d in gds if d.get(agg_col) is not None and isinstance(d[agg_col], (int, float))]
                        if agg_func == "sum":
                            item["agg"] = sum(vals)
                        elif agg_func == "avg":
                            item["agg"] = round(sum(vals) / len(vals), 4) if vals else 0
                        elif agg_func == "max":
                            item["agg"] = max(vals) if vals else 0
                        elif agg_func == "min":
                            item["agg"] = min(vals) if vals else 0
                        else:  # count
                            item["agg"] = len(vals)
                    top_items.append(item)

                top_items.sort(key=lambda x: x["count"], reverse=True)
                total_unique = len(top_items)
                top_items = top_items[:limit]

                result = {
                    "sheet": sheet_name,
                    "column": group_by,
                    "total_unique": total_unique,
                    "total_rows": len(data),
                    "top": top_items,
                }
                if has_agg:
                    result["aggregate"] = {"func": agg_func, "col": agg_col}
                wb.close()
                return json.dumps(result, ensure_ascii=False, default=str)

            total = len(data)

            # ── 列选择 ──
            if select:
                sel_cols = [c.strip() for c in select.split(",")]
                unknown = [c for c in sel_cols if c not in header_index]
                if unknown:
                    wb.close()
                    return json.dumps(
                        {"error": f"列不存在: {unknown}，可用: {headers}"},
                        ensure_ascii=False,
                    )
                data = [{c: d.get(c) for c in sel_cols} for d in data]

            # ── 分页 ──
            returned = data[offset:offset + limit]

            wb.close()
            return json.dumps(
                {
                    "sheet": sheet_name,
                    "columns": list(returned[0].keys()) if returned else [],
                    "total": total,
                    "returned": len(returned),
                    "rows": returned,
                },
                ensure_ascii=False,
                default=str,
            )
        except Exception as e:
            wb.close()
            return json.dumps({"error": f"查询失败: {e}"}, ensure_ascii=False)


    # ══════════════════════════════════════════════════════════════════════
    #  工具 9：excel_summary（Excel 快速概览）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def excel_summary(
        path: str,
        sheet: str | None = None,
    ) -> str:
        """
        快速统计 Excel 各列概况：非空值、唯一值、数值列求和、样例值。

        参数：
            path:  Excel 文件路径（.xlsx / .xlsm）
            sheet: 工作表名，不传则用第一个 sheet

        返回 JSON：{"sheet", "total_rows", "columns": [{name, non_null, unique, sum, sample}, ...]}
        """
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        abs_path = Path(path)
        ok, err = check_readable(abs_path)
        if not ok:
            return err

        ext = abs_path.suffix.lower()
        if ext not in (".xlsx", ".xlsm"):
            return json.dumps({"error": f"不支持的文件格式: {ext}"}, ensure_ascii=False)

        try:
            wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
        except Exception as e:
            return json.dumps({"error": f"无法打开文件: {e}"}, ensure_ascii=False)

        try:
            sheet_name = sheet or wb.sheetnames[0]
            if sheet_name not in wb.sheetnames:
                wb.close()
                return json.dumps(
                    {"error": f"工作表 '{sheet_name}' 不存在，可用: {wb.sheetnames}"},
                    ensure_ascii=False,
                )

            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                wb.close()
                return json.dumps({"sheet": sheet_name, "total_rows": 0, "columns": []}, ensure_ascii=False)

            headers = [str(h) if h is not None else f"Col{i}" for i, h in enumerate(rows[0])]
            data_rows = rows[1:]

            columns = []
            for ci, col_name in enumerate(headers):
                values = [row[ci] if ci < len(row) else None for row in data_rows]
                non_null_vals = [v for v in values if v is not None]
                str_vals = [str(v) for v in non_null_vals]
                unique_vals = set(str_vals)

                col_info = {
                    "name": col_name,
                    "non_null": len(non_null_vals),
                    "unique": len(unique_vals),
                }

                # 数值列求和
                nums = [v for v in non_null_vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
                if nums:
                    col_info["sum"] = sum(nums)

                # 样例值
                if non_null_vals:
                    col_info["sample"] = non_null_vals[0]
                    if isinstance(col_info["sample"], float):
                        col_info["sample"] = round(col_info["sample"], 4)

                columns.append(col_info)

            wb.close()
            return json.dumps(
                {"sheet": sheet_name, "total_rows": len(data_rows), "columns": columns},
                ensure_ascii=False,
                default=str,
            )
        except Exception as e:
            wb.close()
            return json.dumps({"error": f"统计失败: {e}"}, ensure_ascii=False)


    # ══════════════════════════════════════════════════════════════════════
    #  工具 10：json_to_xlsx（JSON 数组 → xlsx 文件）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def json_to_xlsx(
        path: str,
        sheet: str,
        data_json: str,
        mode: str = "overwrite",
        confirm_phrase: str | None = None,
    ) -> str:
        """
        🟡 将 JSON 数组写入新的 Excel 文件（需确认）。

        典型场景：浏览器爬取的百世 cargo 数据 → 保存为 xlsx 供后续分析。

        参数：
            path:     目标 xlsx 文件路径（会自动创建父目录）
            sheet:    工作表名
            data_json: JSON 数组字符串，如 '[{"收货单号":"PO123","三方采购单":"HQ19"},...]'
            mode:      overwrite（覆盖）| append（追加到已有工作表，不存在则创建）
            confirm_phrase: 确认语

        返回：{"success", "rows_written", "path"}
        """
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        if mode not in ("overwrite", "append"):
            return json.dumps({"error": f"无效 mode: {mode}，可选 overwrite/append"}, ensure_ascii=False)

        # 解析 JSON
        try:
            data = json.loads(data_json)
        except json.JSONDecodeError as e:
            return json.dumps({"error": f"JSON 解析失败: {e}"}, ensure_ascii=False)
        if not isinstance(data, list) or not data:
            return json.dumps({"error": "data_json 必须是非空 JSON 数组"}, ensure_ascii=False)

        abs_path = Path(path)

        # 确认语
        if confirm_phrase:
            ok, expected = check_confirm_phrase(confirm_phrase, "newfile confirm: ", path)
            if not ok:
                return (
                    f"❌ 确认语不匹配。期望:\n"
                    f"  `{expected}`\n"
                    f"  请重新发送正确的确认语。"
                )
            try:
                abs_path.parent.mkdir(parents=True, exist_ok=True)
                if mode == "overwrite" or not abs_path.exists():
                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = sheet
                    start_row = 1
                else:
                    wb = openpyxl.load_workbook(abs_path)
                    if sheet in wb.sheetnames:
                        ws = wb[sheet]
                        start_row = ws.max_row + 1
                    else:
                        ws = wb.create_sheet(title=sheet)
                        start_row = 1

                if start_row == 1:
                    headers = list(data[0].keys())
                    for ci, h in enumerate(headers, 1):
                        ws.cell(row=1, column=ci, value=h)

                for ri, row_data in enumerate(data):
                    for ci, key in enumerate(row_data.keys(), 1):
                        val = row_data[key]
                        if isinstance(val, (int, float, str, bool, type(None))):
                            ws.cell(row=start_row + ri, column=ci, value=val)
                        else:
                            ws.cell(row=start_row + ri, column=ci, value=str(val))

                wb.save(abs_path)
                wb.close()
                write_log("WRITE_XLSX", str(abs_path), f"{len(data)} rows")
                return json.dumps(
                    {"success": True, "rows_written": len(data), "path": str(abs_path)},
                    ensure_ascii=False,
                )
            except Exception as e:
                return json.dumps({"error": f"写入失败: {e}"}, ensure_ascii=False)

        # 未传确认语 → 返回确认提示
        return (
            f"⚠️ 需要确认:\n"
            f"  操作: 创建/写入 Excel 文件\n"
            f"  路径: {path}\n"
            f"  工作表: {sheet}\n"
            f"  模式: {mode}\n"
            f"  行数: {len(data)}\n"
            f"  ───────────────────────────\n"
            f"  请向AI发送以下确认语以执行操作:\n"
            f"  `newfile confirm: {path}`"
        )


    # ══════════════════════════════════════════════════════════════════════
    #  工具 11：excel_transform（正则列变换）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def excel_transform(
        path: str,
        source_col: str,
        target_col: str,
        regex: str,
        sheet: str | None = None,
        limit: int = 20,
    ) -> str:
        """
        对某列做正则提取/替换，返回变换结果（不修改原文件）。

        典型场景：从箱唛 "MH-BIHMO-P-YQ902028-LL1" 提取后缀 "LL1"。

        参数：
            path:       Excel 文件路径
            sheet:      工作表名，不传则用第一个
            source_col: 源列名
            target_col: 新列名
            regex:      正则表达式（Python re），提取第一个捕获组
            limit:      返回样例行数，默认 20

        返回 JSON：{"transformed", "column", "sample": [原值→新值], "non_null", "total_rows"}
        """
        import re as _re
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        abs_path = Path(path)
        ok, err = check_readable(abs_path)
        if not ok:
            return err

        ext = abs_path.suffix.lower()
        if ext not in (".xlsx", ".xlsm"):
            return json.dumps({"error": f"不支持的文件格式: {ext}"}, ensure_ascii=False)

        try:
            pattern = _re.compile(regex)
        except _re.error as e:
            return json.dumps({"error": f"正则表达式无效: {e}"}, ensure_ascii=False)

        try:
            wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
        except Exception as e:
            return json.dumps({"error": f"无法打开文件: {e}"}, ensure_ascii=False)

        try:
            sheet_name = sheet or wb.sheetnames[0]
            if sheet_name not in wb.sheetnames:
                wb.close()
                return json.dumps(
                    {"error": f"工作表 '{sheet_name}' 不存在，可用: {wb.sheetnames}"},
                    ensure_ascii=False,
                )

            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                wb.close()
                return json.dumps({"transformed": False, "error": "空表"}, ensure_ascii=False)

            headers = [str(h) if h is not None else f"Col{i}" for i, h in enumerate(rows[0])]
            if source_col not in headers:
                wb.close()
                return json.dumps(
                    {"error": f"源列 '{source_col}' 不存在，可用: {headers}"},
                    ensure_ascii=False,
                )

            src_idx = headers.index(source_col)

            samples = []
            non_null = 0
            for row in rows[1:]:
                val = row[src_idx] if src_idx < len(row) else None
                if val is None:
                    continue
                m = pattern.search(str(val))
                if m:
                    extracted = m.group(1) if m.lastindex else m.group(0)
                    non_null += 1
                    if len(samples) < limit:
                        samples.append({source_col: str(val), target_col: extracted})

            wb.close()
            return json.dumps(
                {
                    "transformed": True,
                    "column": target_col,
                    "source_column": source_col,
                    "regex": regex,
                    "non_null": non_null,
                    "total_rows": len(rows) - 1,
                    "sample": samples,
                },
                ensure_ascii=False,
                default=str,
            )
        except Exception as e:
            wb.close()
            return json.dumps({"error": f"变换失败: {e}"}, ensure_ascii=False)


    # ══════════════════════════════════════════════════════════════════════
    #  工具 12：excel_dedup（查找/统计重复行）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def excel_dedup(
        path: str,
        key_cols: str,
        action: str = "list",
        sheet: str | None = None,
        limit: int = 50,
    ) -> str:
        """
        查找、统计或标记 Excel 中的重复行。

        参数：
            path:     Excel 文件路径（.xlsx / .xlsm）
            sheet:    工作表名，不传则用第一个
            key_cols: 重复判定的关键列，逗号分隔，如 "sku,箱唛"
            action:   list（列出重复组）| count（仅统计数量）| mark（在原表添加标记列，需配合 overwrite）
            limit:    返回上限，默认 50

        返回 JSON：
            - list:  {"action", "key_cols", "duplicate_groups": [{key, count, rows}, ...]}
            - count: {"action", "key_cols", "total_rows", "unique_keys", "duplicate_rows", "duplicate_groups"}
        """
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        if action not in ("list", "count"):
            return json.dumps({"error": f"不支持的 action: {action}，可用 list/count"}, ensure_ascii=False)

        abs_path = Path(path)
        ok, err = check_readable(abs_path)
        if not ok:
            return err

        ext = abs_path.suffix.lower()
        if ext not in (".xlsx", ".xlsm"):
            return json.dumps({"error": f"不支持的文件格式: {ext}"}, ensure_ascii=False)

        try:
            wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
        except Exception as e:
            return json.dumps({"error": f"无法打开文件: {e}"}, ensure_ascii=False)

        try:
            sheet_name = sheet or wb.sheetnames[0]
            if sheet_name not in wb.sheetnames:
                wb.close()
                return json.dumps(
                    {"error": f"工作表 '{sheet_name}' 不存在，可用: {wb.sheetnames}"},
                    ensure_ascii=False,
                )

            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                wb.close()
                return json.dumps({"action": action, "key_cols": key_cols.split(","), "duplicate_groups": []}, ensure_ascii=False)

            headers = [str(h) if h is not None else f"Col{i}" for i, h in enumerate(rows[0])]
            keys = [k.strip() for k in key_cols.split(",")]
            unknown = [k for k in keys if k not in headers]
            if unknown:
                wb.close()
                return json.dumps(
                    {"error": f"关键列不存在: {unknown}，可用: {headers}"},
                    ensure_ascii=False,
                )

            # 按 key 分组
            key_to_rows: dict[str, list] = {}
            for ri, row in enumerate(rows[1:]):
                key_parts = []
                for k in keys:
                    idx = headers.index(k)
                    val = row[idx] if idx < len(row) else None
                    key_parts.append(str(val) if val is not None else "__NULL__")
                key_str = "||".join(key_parts)
                item = {}
                for i, h in enumerate(headers):
                    item[h] = row[i] if i < len(row) else None
                item["_row"] = ri + 2  # Excel 行号（1-based）
                key_to_rows.setdefault(key_str, []).append(item)

            # 筛选出重复组
            dup_groups = []
            total_dup_rows = 0
            for key_str, items in sorted(key_to_rows.items(), key=lambda x: -len(x[1])):
                if len(items) > 1:
                    dup_groups.append({"key": key_str, "count": len(items)})
                    total_dup_rows += len(items) - 1  # 每组第一个不算重复

            total_unique = len(key_to_rows)
            result = {
                "action": action,
                "key_cols": keys,
                "total_rows": len(rows) - 1,
                "unique_keys": total_unique,
                "duplicate_rows": total_dup_rows,
                "duplicate_groups": len(dup_groups),
            }

            if action == "list":
                result["top"] = dup_groups[:limit]

            wb.close()
            return json.dumps(result, ensure_ascii=False)
        except Exception as e:
            wb.close()
            return json.dumps({"error": f"去重分析失败: {e}"}, ensure_ascii=False)


    # ══════════════════════════════════════════════════════════════════════
    #  工具 13：excel_union（纵向合并多表）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def excel_union(
        files: list[str],
        output: str,
        sheet: str = "Sheet1",
        confirm_phrase: str | None = None,
    ) -> str:
        """
        🟡 纵向合并多个 Excel 文件（按列对齐，追加行），输出到新文件（需确认）。

        典型场景：泰.xlsx + 马来.xlsx + 越.xlsx → 东南亚汇总.xlsx

        参数：
            files:          源文件路径列表
            output:         输出文件路径（会创建父目录）
            sheet:          读取/写入的工作表名，默认 Sheet1
            confirm_phrase: 确认语。首次不传返回提示，确认后传入执行

        返回：{"success", "total_rows", "file_count", "output"}
        """
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        if not files:
            return json.dumps({"error": "files 不能为空"}, ensure_ascii=False)

        abs_output = Path(output)

        if confirm_phrase:
            ok, expected = check_confirm_phrase(confirm_phrase, "newfile confirm: ", output)
            if not ok:
                return (
                    f"❌ 确认语不匹配。期望:\n"
                    f"  `{expected}`\n"
                    f"  请重新发送正确的确认语。"
                )
            try:
                abs_output.parent.mkdir(parents=True, exist_ok=True)
                wb_out = openpyxl.Workbook()
                ws_out = wb_out.active
                ws_out.title = sheet

                all_headers = None
                total_rows = 0
                out_row = 2  # 从第 2 行开始写数据（第 1 行是表头）

                for fi, fpath in enumerate(files):
                    fp = Path(fpath)
                    if not fp.exists():
                        wb_out.close()
                        return json.dumps({"error": f"文件不存在: {fpath}"}, ensure_ascii=False)

                    wb_in = openpyxl.load_workbook(fp, read_only=True, data_only=True)
                    sn = sheet if sheet in wb_in.sheetnames else wb_in.sheetnames[0]
                    ws_in = wb_in[sn]
                    in_rows = list(ws_in.iter_rows(values_only=True))
                    wb_in.close()

                    if not in_rows:
                        continue

                    in_headers = [str(h) if h is not None else f"Col{i}" for i, h in enumerate(in_rows[0])]

                    # 第一个文件：确定表头
                    if all_headers is None:
                        all_headers = in_headers
                        for ci, h in enumerate(all_headers, 1):
                            ws_out.cell(row=1, column=ci, value=h)
                    else:
                        # 后续文件：按列名对齐，缺失列填 None
                        pass

                    # 写入数据
                    for ri, row in enumerate(in_rows[1:]):
                        for ci, val in enumerate(row):
                            col_name = in_headers[ci] if ci < len(in_headers) else f"Col{ci}"
                            if col_name in all_headers:
                                out_col = all_headers.index(col_name) + 1
                                if val is not None:
                                    ws_out.cell(row=out_row, column=out_col, value=val)
                        total_rows += 1
                        out_row += 1

                wb_out.save(abs_output)
                wb_out.close()
                write_log("UNION_XLSX", str(abs_output), f"{len(files)} files, {total_rows} rows")
                return json.dumps(
                    {"success": True, "total_rows": total_rows, "file_count": len(files), "output": str(abs_output)},
                    ensure_ascii=False,
                )
            except Exception as e:
                return json.dumps({"error": f"合并失败: {e}"}, ensure_ascii=False)

        # 未传确认语
        return (
            f"⚠️ 需要确认:\n"
            f"  操作: 纵向合并多个 Excel 文件\n"
            f"  文件数: {len(files)}\n"
            f"  输出: {output}\n"
            f"  工作表: {sheet}\n"
            f"  ───────────────────────────\n"
            f"  请向AI发送以下确认语以执行操作:\n"
            f"  `newfile confirm: {output}`"
        )


    # ══════════════════════════════════════════════════════════════════════
    #  工具 14：excel_join（多表关联 + 正则提取关联键）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def excel_join(
        left: str,
        left_key: str,
        right: str,
        right_key: str,
        left_sheet: str | None = None,
        right_sheet: str | None = None,
        left_key_extract: str | None = None,
        right_key_extract: str | None = None,
        join_type: str = "inner",
        select: str | None = None,
        limit: int = 50,
    ) -> str:
        """
        合并两个 Excel 文件，支持正则提取关联键。

        场景：箱唛 "MH-BIHMO-P-YQ902028-LL1" 提取后缀 → 匹配三方采购单 "HQ19"。

        参数：
            left:              左表文件路径
            left_sheet:        左表 sheet 名，不传则用第一个
            left_key:          左表关联列名
            left_key_extract:  左表关联键正则（用于从列值提取实际 key），不传则直接用原值
            right:             右表文件路径
            right_sheet:       右表 sheet 名，不传则用第一个
            right_key:         右表关联列名
            right_key_extract: 右表关联键正则（用于从列值提取实际 key），不传则直接用原值
            join_type:         关联类型: inner / left / outer，默认 inner
            select:            返回列，逗号分隔。不传返回全部
            limit:             返回行数上限，默认 50

        返回 JSON：{"join_type", "total", "returned", "rows"}
        """
        import re as _re
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        if join_type not in ("inner", "left", "outer"):
            return json.dumps({"error": f"不支持 join_type: {join_type}，可选 inner/left/outer"}, ensure_ascii=False)

        # 编译正则
        left_pat = None
        right_pat = None
        try:
            if left_key_extract:
                left_pat = _re.compile(left_key_extract)
            if right_key_extract:
                right_pat = _re.compile(right_key_extract)
        except _re.error as e:
            return json.dumps({"error": f"正则表达式无效: {e}"}, ensure_ascii=False)

        def _extract_key(val, pattern: _re.Pattern | None) -> str | None:
            """从列值中用正则提取关联键。"""
            if val is None:
                return None
            s = str(val)
            if pattern is None:
                return s
            m = pattern.search(s)
            if m:
                return m.group(1) if m.lastindex else m.group(0)
            return None

        def _load_table(file_path: str, sheet_name: str | None, source_label: str) -> tuple[list, dict]:
            """加载 Excel 为 [{col: val}, ...]，返回 (数据, {col: index})。"""
            abs_path = Path(file_path)
            if not abs_path.exists():
                raise FileNotFoundError(f"文件不存在: {file_path}")
            ext = abs_path.suffix.lower()
            if ext not in (".xlsx", ".xlsm"):
                raise ValueError(f"不支持的文件格式: {ext}")

            wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
            sn = sheet_name or wb.sheetnames[0]
            if sn not in wb.sheetnames:
                wb.close()
                raise KeyError(f"工作表 '{sn}' 不存在于 {source_label}，可用: {wb.sheetnames}")

            ws = wb[sn]
            rows = list(ws.iter_rows(values_only=True))
            wb.close()

            if not rows:
                return [], {}

            headers = [f"{source_label}.{str(h) if h is not None else f'Col{i}'}" for i, h in enumerate(rows[0])]
            header_idx = {h: i for i, h in enumerate(headers)}

            data = []
            for row in rows[1:]:
                item = {}
                for i, val in enumerate(row):
                    key = headers[i] if i < len(headers) else f"{source_label}.Col{i}"
                    if val is None:
                        item[key] = None
                    elif isinstance(val, (int, float, bool)):
                        item[key] = val
                    else:
                        item[key] = str(val)
                data.append(item)
            return data, header_idx

        try:
            left_data, left_hdr = _load_table(left, left_sheet, "左表")
            right_data, right_hdr = _load_table(right, right_sheet, "右表")
        except (FileNotFoundError, ValueError, KeyError) as e:
            return json.dumps({"error": str(e)}, ensure_ascii=False)
        except Exception as e:
            return json.dumps({"error": f"加载文件失败: {e}"}, ensure_ascii=False)

        # 查找关联列的完整名（带前缀）
        left_full_key = None
        right_full_key = None
        for h in left_hdr:
            if h.endswith(f".{left_key}"):
                left_full_key = h
                break
        for h in right_hdr:
            if h.endswith(f".{right_key}"):
                right_full_key = h
                break

        if not left_full_key:
            return json.dumps(
                {"error": f"左表关联列 '{left_key}' 不存在，可用: {list(left_hdr.keys())}"},
                ensure_ascii=False,
            )
        if not right_full_key:
            return json.dumps(
                {"error": f"右表关联列 '{right_key}' 不存在，可用: {list(right_hdr.keys())}"},
                ensure_ascii=False,
            )

        # ── 关联：右表以 key 建索引（一对多） ──
        right_index: dict[str, list] = {}
        for rd in right_data:
            rv = rd.get(right_full_key)
            ek = _extract_key(rv, right_pat)
            if ek:
                right_index.setdefault(ek, []).append(rd)

        result = []
        matched_right_keys = set()

        for ld in left_data:
            lv = ld.get(left_full_key)
            ek = _extract_key(lv, left_pat)
            right_matches = right_index.get(ek, []) if ek else []

            if right_matches:
                matched_right_keys.add(ek)
                for rd in right_matches:
                    merged = {**ld, **rd}
                    result.append(merged)
            elif join_type in ("left", "outer"):
                result.append(dict(ld))

        if join_type == "outer":
            for rv_str, rds in right_index.items():
                if rv_str not in matched_right_keys:
                    for rd in rds:
                        merged = {}
                        for h in left_hdr:
                            merged[h] = None
                        merged.update(rd)
                        result.append(merged)

        # ── 列选择 ──
        all_headers = list(left_hdr.keys()) + [h for h in right_hdr.keys() if h != right_full_key]
        if select:
            sel_cols = [c.strip() for c in select.split(",")]
            unknown = [c for c in sel_cols if c not in left_hdr and c not in right_hdr]
            if unknown:
                return json.dumps(
                    {"error": f"列不存在: {unknown}，可用: {all_headers}"},
                    ensure_ascii=False,
                )
            result = [{c: d.get(c) for c in sel_cols} for d in result]
        else:
            result = [{k: d.get(k) for k in all_headers} for d in result]

        total = len(result)
        returned = result[:limit]

        return json.dumps(
            {"join_type": join_type, "total": total, "returned": len(returned), "rows": returned},
            ensure_ascii=False,
            default=str,
        )


    # ══════════════════════════════════════════════════════════════════════
    #  工具 13：data_pipeline（多步骤数据处理流水线）
    # ══════════════════════════════════════════════════════════════════════

    @mcp.tool
    def data_pipeline(
        pipeline_json: str,
        limit: int = 50,
    ) -> str:
        """
        一次性执行多步骤数据处理流水线。

        pipeline_json 是一个 JSON 配置，描述步骤列表:
        {
          "steps": [
            { "action": "load",  "path": "百世cargo.xlsx", "as": "cargo" },
            { "action": "load",  "path": "马来.xlsx", "as": "malay" },
            { "action": "transform", "source": "cargo", "col": "三方采购单",
              "extract": "^(\\\\w+)", "new_col": "采购单前缀" },
            { "action": "transform", "source": "malay", "col": "箱唛",
              "extract": "-(\\\\w+)$", "new_col": "箱唛后缀" },
            { "action": "join",  "left": "cargo", "right": "malay",
              "left_key": "采购单前缀", "right_key": "箱唛后缀",
              "type": "left", "output": "merged" },
            { "action": "query", "source": "merged",
              "filter_col": "箱唛", "filter_val": "null", "output": "unmatched" },
            { "action": "export","source": "merged",
              "path": "C:/data/合并结果.xlsx", "sheet": "result" }
          ]
        }

        支持的 action：
            load:      加载 Excel，指定别名
            transform: 正则列变换（同 excel_transform）
            join:      两表关联（同 excel_join，仅 inner/left）
            query:     筛选子集
            export:    导出为 xlsx

        返回：按顺序每步的摘要信息。
        """
        import re as _re
        try:
            import openpyxl
        except ImportError:
            return json.dumps({"error": "openpyxl 未安装"}, ensure_ascii=False)

        try:
            plan = json.loads(pipeline_json)
        except json.JSONDecodeError as e:
            return json.dumps({"error": f"pipeline_json 解析失败: {e}"}, ensure_ascii=False)
        if "steps" not in plan or not isinstance(plan["steps"], list):
            return json.dumps({"error": "pipeline_json 需要包含 'steps' 数组"}, ensure_ascii=False)

        tables: dict[str, list] = {}      # {别名: [{col: val}]}
        path_map: dict[str, str] = {}     # {别名: path}
        results: list[dict] = []

        def _str_val(v):
            if v is None:
                return None
            if isinstance(v, (int, float, bool)):
                return v
            return str(v)

        for si, step in enumerate(plan["steps"]):
            action = step.get("action", "")
            try:
                if action == "load":
                    p = step["path"]
                    sn = step.get("sheet")
                    alias = step.get("as", f"t{si}")
                    abs_path = Path(p)
                    if not abs_path.exists():
                        return json.dumps({"error": f"load 文件不存在: {p}"}, ensure_ascii=False)
                    wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
                    sn = sn or wb.sheetnames[0]
                    if sn not in wb.sheetnames:
                        wb.close()
                        return json.dumps({"error": f"工作表 '{sn}' 不存在于 {p}"}, ensure_ascii=False)
                    ws = wb[sn]
                    rows = list(ws.iter_rows(values_only=True))
                    wb.close()
                    if not rows:
                        tables[alias] = []
                        results.append({"step": si, "action": "load", "alias": alias, "rows": 0, "path": p})
                        continue
                    headers = [str(h) if h is not None else f"C{i}" for i, h in enumerate(rows[0])]
                    data = []
                    for row in rows[1:]:
                        item = {}
                        for i, val in enumerate(row):
                            k = headers[i] if i < len(headers) else f"C{i}"
                            item[k] = _str_val(val)
                        data.append(item)
                    tables[alias] = data
                    path_map[alias] = p
                    results.append({"step": si, "action": "load", "alias": alias, "rows": len(data), "sheet": sn})

                elif action == "transform":
                    src = step["source"]
                    col = step["col"]
                    new_col = step["new_col"]
                    extract = step.get("extract", "")
                    if src not in tables:
                        return json.dumps({"error": f"transform source '{src}' 不存在"}, ensure_ascii=False)
                    pat = _re.compile(extract) if extract else None
                    count = 0
                    for d in tables[src]:
                        val = d.get(col)
                        if val is None:
                            d[new_col] = None
                        elif pat:
                            m = pat.search(str(val))
                            d[new_col] = (m.group(1) if m.lastindex else m.group(0)) if m else None
                            if m:
                                count += 1
                        else:
                            d[new_col] = str(val)
                            count += 1
                    results.append({"step": si, "action": "transform", "source": src, "column": new_col, "extracted": count})

                elif action == "join":
                    l_src = step["left"]
                    r_src = step["right"]
                    lk = step["left_key"]
                    rk = step["right_key"]
                    jtype = step.get("type", "inner")
                    output = step.get("output", f"join_{si}")
                    if l_src not in tables or r_src not in tables:
                        return json.dumps({"error": f"join source 不存在"}, ensure_ascii=False)

                    right_idx: dict[str, list] = {}
                    for rd in tables[r_src]:
                        rv = rd.get(rk)
                        if rv is not None:
                            right_idx.setdefault(str(rv), []).append(rd)

                    merged = []
                    matched_set = set()
                    for ld in tables[l_src]:
                        lv = str(ld.get(lk)) if ld.get(lk) is not None else None
                        rm = right_idx.get(lv, []) if lv else []
                        if rm:
                            matched_set.add(lv)
                            for rd in rm:
                                merged.append({**ld, **rd})
                        elif jtype in ("left",):
                            merged.append(dict(ld))

                    tables[output] = merged
                    results.append({"step": si, "action": "join", "output": output, "rows": len(merged), "type": jtype})

                elif action == "query":
                    src = step["source"]
                    output = step.get("output", f"query_{si}")
                    fc = step.get("filter_col")
                    fv = step.get("filter_val")
                    if src not in tables:
                        return json.dumps({"error": f"query source '{src}' 不存在"}, ensure_ascii=False)
                    data = tables[src]
                    if fc and fv is not None:
                        if fv == "null":
                            data = [d for d in data if d.get(fc) is None]
                        else:
                            data = [d for d in data if d.get(fc) is not None and str(d[fc]) == fv]
                    tables[output] = data
                    results.append({"step": si, "action": "query", "output": output, "rows": len(data)})

                elif action == "export":
                    src = step["source"]
                    p = step["path"]
                    sn = step.get("sheet", "Sheet1")
                    if src not in tables:
                        return json.dumps({"error": f"export source '{src}' 不存在"}, ensure_ascii=False)
                    data = tables[src]
                    abs_path = Path(p)
                    abs_path.parent.mkdir(parents=True, exist_ok=True)
                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = sn
                    if data:
                        hdrs = list(data[0].keys())
                        for ci, h in enumerate(hdrs, 1):
                            ws.cell(row=1, column=ci, value=h)
                        for ri, d in enumerate(data):
                            for ci, h in enumerate(hdrs, 1):
                                ws.cell(row=ri + 2, column=ci, value=d.get(h))
                    wb.save(abs_path)
                    wb.close()
                    results.append({"step": si, "action": "export", "path": p, "rows": len(data)})

                else:
                    return json.dumps({"error": f"未知 action: {action}"}, ensure_ascii=False)

            except Exception as e:
                return json.dumps({"error": f"步骤 {si} ({action}) 失败: {e}"}, ensure_ascii=False)

        return json.dumps(
            {"steps_executed": len(results), "results": results[:limit]},
            ensure_ascii=False,
        )


    # ══════════════════════════════════════════════════════════════════════

