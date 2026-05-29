"""
Excel 数据处理命令行工具 — 通过命令行参数完成数据操作，无需写代码。

用法: python cli.py <子命令> [参数]

=============================================================================
Python vs Java 语法对照 (CLI 部分)
=============================================================================

【if __name__ == "__main__" — Java 的 main 方法】
  Java:  public static void main(String[] args) { ... }
  Python: if __name__ == "__main__":
              main()
  当直接运行脚本时 __name__ 等于 "__main__"；当被 import 时则等于模块名。
  这比 Java 的 main 方法更灵活：同一个文件既可导入也可独立运行。

【argparse = Java 的 ArgsParser / picocli】
  Python 标准库自带的命令行解析，无需第三方依赖

【f-string = Java String.format 或 "..." + var】
  f"Hello {name}"  等价于  "Hello " + name  或  String.format("Hello %s", name)

【三元表达式 = Java 三元运算符】
  a if condition else b  等价于  condition ? a : b

【列表推导式 + 条件 = Java Stream.filter + map】
  [x.strip() for x in s.split(",") if x]  等价于:
    Stream.of(s.split(",")).filter(x -> !x.isEmpty()).map(String::strip).toList()

【Python 没有 switch-case，用 if/elif 代替】
  Java 的 switch / 新式 switch 表达式 → Python 用 if...elif...elif

【dict / 字典 = Java Map】
  创建: {"key": "value"}  等价于  Map.of("key", "value")
  取值: d.get("key", default)  等价于  map.getOrDefault("key", default)

【try/except = Java try/catch】
  Java:  try { ... } catch (NumberFormatException e) { }
  Python: try: ...  except ValueError: ...  (pass = 什么都不做)

【startswith / split / strip = Java 同名方法】
  这些字符串方法在 Python 和 Java 中几乎一样

【in 运算符 = Java contains】
  Python: if "a" in "abc"  → True
  Java:   "abc".contains("a")  → true
  对于列表: if 3 in [1,2,3]  → True
  Java:       List.of(1,2,3).contains(3)  → true
=============================================================================
"""
import argparse  # Python 标准库的命令行参数解析器
import json
import sys
from pathlib import Path
# 从 processor 模块导入 ExcelProcessor 类，重命名为 EP
# 等价于 Java: import static processor.ExcelProcessor;  (然后直接用方法)
from processor import ExcelProcessor as EP


# ===========================================================================
# 辅助方法
# ===========================================================================

def _write_file(df, output, sheet="Sheet1"):
    """
    根据文件后缀自动选择格式写入。
    Path(output).suffix → 获取文件后缀 (如 .xlsx)
    """
    suffix = Path(output).suffix.lower()
    if suffix in (".csv", ".tsv"):
        EP.write(df, output)
    else:
        EP.write(df, output, sheet_name=sheet)
    # df.shape[0] = 行数, df.shape[1] = 列数
    # :, 是千分位格式化: 12345 → 12,345
    print(f"[OK] Written to {output}  ({df.shape[0]:,} rows x {df.shape[1]:,} cols)")


def _show(df, max_rows=40):
    """
    在控制台打印 DataFrame。

    __import__("pandas"): 动态导入，等价于 import pandas as pd
    set_option 设置显示参数：
      display.max_columns=None  → 不限列数
      display.width=200         → 控制台宽度
    """
    pd = __import__("pandas")
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 200)
    pd.set_option("display.max_rows", max_rows)
    # to_string(index=False): 不显示行号
    print(df.to_string(index=False))


def _parse_kv_pairs(raw: str) -> dict:
    """
    将 "old1=new1,old2=new2" 格式的字符串解析为字典。
    split("=", 1) 中的 1 表示最多分割一次，避免值中包含 = 时出错。
    """
    out = {}
    for part in raw.split(","):
        if "=" in part:
            k, v = part.split("=", 1)  # 只用第一个 = 分割
            out[k.strip()] = v.strip()  # strip() 去空白 = Java trim()
    return out


# ===========================================================================
# 主函数 — 命令行入口
# ===========================================================================

def main():
    # argparse: Python 标准库的 CLI 框架，不需要额外依赖
    # 类似 Java 的 picocli / JCommander
    parser = argparse.ArgumentParser(
        prog="xltool",
        description="Excel/CSV 数据处理 CLI — 清洗、筛选、合并、分析等。",
    )
    # add_subparsers: 定义子命令，如 git commit / git push
    # dest="cmd" 表示用户输入的子命令名会存到 args.cmd 里
    sub = parser.add_subparsers(dest="cmd", help="可用的子命令")

    # ---- info: 查看文件基本信息 ---------------------------------------------
    p = sub.add_parser("info", help="查看文件信息")
    p.add_argument("file")                             # 位置参数 (必填)
    p.add_argument("--sheet", default=0)               # 可选参数 (--开头)
    p.add_argument("--json", action="store_true")      # action="store_true" → 布尔开关

    # ---- read: 读取并显示内容 ------------------------------------------------
    p = sub.add_parser("read", help="读取并显示文件内容")
    p.add_argument("file")
    p.add_argument("--sheet", default=0)
    p.add_argument("--cols", help="指定列 (逗号分隔)")
    p.add_argument("--head", type=int, default=20)     # type=int → 参数转为整数

    # ---- sheets: 列出sheet名 -------------------------------------------------
    p = sub.add_parser("sheets", help="列出所有 Sheet 名")
    p.add_argument("file")                              # 需要补充file参数

    # ---- clean: 数据清洗 ----------------------------------------------------
    p = sub.add_parser("clean", help="清洗数据")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)     # required=True → 必填选项
    p.add_argument("--sheet", default=0)
    p.add_argument("--drop-dupes", action="store_true", help="删除重复行")
    p.add_argument("--dupes-subset", help="按哪些列判断重复 (逗号分隔)")
    p.add_argument("--fill-na", help="填充空值")
    p.add_argument("--fill-na-cols", help="只填充哪些列 (逗号分隔)")
    p.add_argument("--drop-na", action="store_true", help="删除含空值的行")
    p.add_argument("--strip", action="store_true", help="去除字符串首尾空白")
    p.add_argument("--clean-names", action="store_true", help="规范化列名")

    # ---- filter: 数据筛选 ---------------------------------------------------
    p = sub.add_parser("filter", help="筛选数据")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)
    p.add_argument("--column", "-c", required=True, help="筛选列")
    p.add_argument("--op", required=True,
                   choices=["eq","ne","gt","ge","lt","le","contains",
                            "not_contains","between","in","not_in","isna","notna","regex"],
                   help="操作符: eq=等于 ne=不等于 gt=大于 ge=大于等于 lt=小于 le=小于等于")
    p.add_argument("--value", "-v", help="筛选值 / between的低值")
    p.add_argument("--value2", help="between的高值 / in的逗号分隔列表")

    # ---- sort: 排序 ---------------------------------------------------------
    p = sub.add_parser("sort", help="排序")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)
    p.add_argument("--by", required=True, help="排序列 (逗号分隔多列)")
    p.add_argument("--descending", action="store_true", help="降序 (默认升序)")

    # ---- transform: 列变换 --------------------------------------------------
    p = sub.add_parser("transform", help="列变换操作")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)
    p.add_argument("--drop", help="要删除的列 (逗号分隔)")
    p.add_argument("--rename", help="重命名: 旧名=新名,旧名2=新名2")
    p.add_argument("--add", help="新增列: 列名=值")
    p.add_argument("--add-index", help="添加序号列 (指定列名)")
    p.add_argument("--convert", help="类型转换: 列名=类型 (int/float/str/datetime/category/bool)")
    p.add_argument("--formula", help="公式列: 新列名=表达式 (如 total=price*qty)")
    p.add_argument("--replace", help="替换: 列名=旧值->新值")
    p.add_argument("--split", help="拆分列: 列名:分隔符[:新列1,新列2]")
    p.add_argument("--merge-cols", help="合并列: 列1,列2:新列名:分隔符")
    p.add_argument("--reorder", help="列排序 (逗号分隔)")
    p.add_argument("--select", help="只保留这些列 (逗号分隔)")

    # ---- merge: 表关联 (JOIN) -----------------------------------------------
    p = sub.add_parser("merge", help="两表关联 (SQL JOIN)")
    p.add_argument("left")                               # 左表
    p.add_argument("right")                              # 右表
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet-left", default=0)
    p.add_argument("--sheet-right", default=0)
    p.add_argument("--on", help="共同关联列")
    p.add_argument("--left-on", help="左表关联列")
    p.add_argument("--right-on", help="右表关联列")
    p.add_argument("--how", default="inner",
                   choices=["inner","left","right","outer"],
                   help="连接方式: inner/left/right/outer")

    # ---- vlookup: 模拟 Excel VLOOKUP ----------------------------------------
    p = sub.add_parser("vlookup", help="Excel VLOOKUP 式查找匹配")
    p.add_argument("input")
    p.add_argument("lookup")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--key", required=True, help="主表关联列")
    p.add_argument("--lookup-key", required=True, help="查找表关联列")
    p.add_argument("--value", required=True, help="要取值的列名")
    p.add_argument("--default", help="未匹配时的默认值")

    # ---- concat: 纵向/横向拼接 ----------------------------------------------
    p = sub.add_parser("concat", help="拼接多个文件")
    p.add_argument("files", nargs="+", help="要拼接的文件列表")  # nargs="+" → 至少一个
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--axis", type=int, default=0, choices=[0, 1],
                   help="0=纵向追加(默认) 1=横向拼接")

    # ---- groupby: 分组聚合 -------------------------------------------------
    p = sub.add_parser("groupby", help="分组聚合 (SQL GROUP BY)")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)
    p.add_argument("--by", required=True, help="分组列 (逗号分隔)")
    p.add_argument("--target", required=True, help="要聚合的列")
    p.add_argument("--agg", default="sum",
                   help="聚合函数: sum/mean/count/min/max/std/median/nunique")

    # ---- pivot: 透视表 -----------------------------------------------------
    p = sub.add_parser("pivot", help="数据透视表")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)
    p.add_argument("--index", required=True, help="行标签 (逗号分隔)")
    p.add_argument("--columns", help="列标签 (逗号分隔)")
    p.add_argument("--values", required=True, help="值列 (逗号分隔)")
    p.add_argument("--agg", default="mean", help="聚合方式: sum/mean/count/...")

    # ---- stats: 统计分析 ---------------------------------------------------
    p = sub.add_parser("stats", help="统计分析")
    p.add_argument("input")
    p.add_argument("--sheet", default=0)
    p.add_argument("--describe", action="store_true", help="描述性统计")
    p.add_argument("--value-counts", help="值频次统计 (指定列名)")
    p.add_argument("--value-counts-n", type=int, default=20, help="显示前N条")
    p.add_argument("--corr", action="store_true", help="相关系数矩阵")
    p.add_argument("--unique", help="唯一值列表 (指定列名)")
    p.add_argument("--nulls", action="store_true", help="空值统计表")
    p.add_argument("--outliers", help="异常值检测 (指定列名)")
    p.add_argument("--outliers-method", default="iqr",
                   choices=["iqr","zscore"], help="检测方法: iqr/zscore")
    p.add_argument("--output", "-o", help="输出文件 (可选)")

    # ---- convert: 格式转换 --------------------------------------------------
    p = sub.add_parser("convert", help="文件格式转换 (xlsx↔csv)")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)

    # ---- sample: 随机抽样 ---------------------------------------------------
    p = sub.add_parser("sample", help="随机抽样")
    p.add_argument("input")
    p.add_argument("--output", "-o", required=True)
    p.add_argument("--sheet", default=0)
    p.add_argument("--n", type=int, default=100, help="抽样数量")

    # =========================================================================
    # 解析参数
    # =========================================================================
    # parse_args() 解析命令行参数，如果用户输入不合法会自动报错并退出
    args = parser.parse_args()

    # 用户没有输入子命令时，打印帮助信息
    if args.cmd is None:
        parser.print_help()
        return  # return 直接退出函数 (类似 Java 的 return;)

    # =========================================================================
    # 路由: 根据子命令分发到不同的处理逻辑
    # Python 没有 switch-case，用 if/elif 链代替
    # =========================================================================

    if args.cmd == "info":
        df = EP.read(args.file, sheet_name=args.sheet)
        info = EP.info(df)
        if args.json:
            # json.dumps: 将字典序列化为 JSON 字符串
            # ensure_ascii=False: 中文不转义 (Java: new Gson().toJson(obj))
            print(json.dumps(info, ensure_ascii=False, indent=2, default=str))
        else:
            print(f"文件:        {args.file}")
            print(f"大小:        {info['shape'][0]} 行 x {info['shape'][1]} 列")
            print(f"内存:        {info['memory_mb']} MB")
            print(f"列名:        {', '.join(info['columns'])}")  # join = Java String.join
            if info["null_counts"]:
                print("空值统计:")
                # .items() 返回 (key, value) 元组对，等价于 Java Map.entrySet()
                for c, n in info["null_counts"].items():
                    if n > 0:
                        print(f"  {c}: {n} ({info['null_pct'][c]}%)")

    elif args.cmd == "read":
        # 三元表达式: 如果 args.cols 为真则 split，否则 None
        cols = [c.strip() for c in args.cols.split(",")] if args.cols else None
        df = EP.read(args.file, sheet_name=args.sheet, columns=cols)
        _show(df.head(args.head))

    elif args.cmd == "sheets":
        for name in EP.sheet_names(args.file):
            print(name)

    elif args.cmd == "clean":
        df = EP.read(args.input, sheet_name=args.sheet)
        if args.clean_names:
            df = EP.clean_column_names(df)
        if args.drop_dupes:
            subset = [c.strip() for c in args.dupes_subset.split(",")] if args.dupes_subset else None
            df = EP.drop_duplicates(df, subset=subset)
        if args.drop_na:
            df = EP.drop_na(df)
        if args.fill_na is not None:
            cols = [c.strip() for c in args.fill_na_cols.split(",")] if args.fill_na_cols else None
            val = args.fill_na
            # try/except = Java try/catch
            # pass 关键字 = 什么都不做 (Java 中直接留空 catch 块)
            try:
                # 尝试将字符串转为数字，如果失败则保持原始字符串
                val = float(val) if "." in val else int(val)
            except ValueError:
                pass
            df = EP.fill_na(df, value=val if val != "__empty__" else "", columns=cols)
        if args.strip:
            df = EP.strip_str(df)
        _write_file(df, args.output)

    elif args.cmd == "filter":
        df = EP.read(args.input, sheet_name=args.sheet)
        # 元组解包: 一行代码给三个变量赋值
        col, op, v = args.column, args.op, args.value

        # 无 switch-case，用 if/elif
        if op == "eq":
            df = EP.filter_eq(df, col, v)
        elif op == "ne":
            df = EP.filter_ne(df, col, v)
        elif op == "gt":
            df = EP.filter_gt(df, col, float(v))   # float() 类型转换, 类似 Java Double.parseDouble
        elif op == "ge":
            df = EP.filter_ge(df, col, float(v))
        elif op == "lt":
            df = EP.filter_lt(df, col, float(v))
        elif op == "le":
            df = EP.filter_le(df, col, float(v))
        elif op == "contains":
            df = EP.filter_contains(df, col, v)
        elif op == "not_contains":
            df = EP.filter_not_contains(df, col, v)
        elif op == "between":
            df = EP.filter_between(df, col, float(v), float(args.value2))
        elif op == "in":
            vals = [x.strip() for x in (args.value2 or v).split(",")]
            df = EP.filter_in(df, col, vals)
        elif op == "not_in":
            vals = [x.strip() for x in (args.value2 or v).split(",")]
            df = EP.filter_not_in(df, col, vals)
        elif op == "isna":
            df = EP.filter_isna(df, col)
        elif op == "notna":
            df = EP.filter_notna(df, col)
        elif op == "regex":
            df = EP.filter_by_regex(df, col, v)
        _write_file(df, args.output)

    elif args.cmd == "sort":
        df = EP.read(args.input, sheet_name=args.sheet)
        by = [c.strip() for c in args.by.split(",")]
        # ascending=not args.descending: not 是布尔取反 (Java: !)
        df = EP.sort(df, by=by, ascending=not args.descending)
        _write_file(df, args.output)

    elif args.cmd == "transform":
        df = EP.read(args.input, sheet_name=args.sheet)
        if args.drop:
            df = EP.drop_column(df, [c.strip() for c in args.drop.split(",")])
        if args.rename:
            df = EP.rename_column(df, _parse_kv_pairs(args.rename))
        if args.add:
            name, val = args.add.split("=", 1)  # split("=", 1) 只分一次
            df = EP.add_column(df, name.strip(), val.strip())
        if args.add_index:
            df = EP.add_index_column(df, name=args.add_index)
        if args.formula:
            name, expr = args.formula.split("=", 1)
            df = EP.apply_formula(df, name.strip(), expr.strip())
        if args.convert:
            col, dtype = args.convert.split("=", 1)
            df = EP.convert_type(df, col.strip(), dtype.strip())
        if args.replace:
            col, pair = args.replace.split("=", 1)
            old, new = pair.split("->", 1)
            df = EP.replace_values(df, col.strip(), old.strip(), new.strip())
        if args.split:
            parts = args.split.split(":")
            col = parts[0].strip()
            # Python 的 if/else 表达式可内联在赋值右侧
            delim = parts[1] if len(parts) > 1 else ","
            names = [n.strip() for n in parts[2].split(",")] if len(parts) > 2 else None
            df = EP.split_column(df, col, delim, names)
        if args.merge_cols:
            parts = args.merge_cols.split(":")
            cols = [c.strip() for c in parts[0].split(",")]
            new_name = parts[1].strip() if len(parts) > 1 else "merged"
            delim = parts[2] if len(parts) > 2 else ""
            df = EP.merge_columns(df, cols, new_name, delim)
        if args.reorder:
            df = EP.reorder_columns(df, [c.strip() for c in args.reorder.split(",")])
        if args.select:
            df = EP.filter_columns(df, [c.strip() for c in args.select.split(",")])
        _write_file(df, args.output)

    elif args.cmd == "merge":
        left = EP.read(args.left, sheet_name=args.sheet_left)
        right = EP.read(args.right, sheet_name=args.sheet_right)
        df = EP.merge(left, right, on=args.on, left_on=args.left_on,
                      right_on=args.right_on, how=args.how)
        _write_file(df, args.output)

    elif args.cmd == "vlookup":
        df = EP.read(args.input)
        lookup = EP.read(args.lookup)
        result = EP.vlookup(df, lookup, args.key, args.lookup_key,
                            args.value, args.default)
        _write_file(result, args.output)

    elif args.cmd == "concat":
        # 列表推导式: 一次读取所有文件
        dfs = [EP.read(f) for f in args.files]
        df = EP.concat(dfs, axis=args.axis)
        _write_file(df, args.output)

    elif args.cmd == "groupby":
        df = EP.read(args.input, sheet_name=args.sheet)
        by = [c.strip() for c in args.by.split(",")]
        df = EP.groupby(df, by=by, target=args.target, agg=args.agg)
        _write_file(df, args.output)

    elif args.cmd == "pivot":
        df = EP.read(args.input, sheet_name=args.sheet)
        index = [c.strip() for c in args.index.split(",")]
        columns = [c.strip() for c in args.columns.split(",")] if args.columns else None
        values = [c.strip() for c in args.values.split(",")]
        result = EP.pivot_table(df, index=index, columns=columns, values=values,
                                aggfunc=args.agg)
        _write_file(result, args.output)

    elif args.cmd == "stats":
        df = EP.read(args.input, sheet_name=args.sheet)
        if args.describe:
            print("=== 描述性统计 ===")
            _show(EP.describe(df), max_rows=100)
        if args.value_counts:
            vc = EP.value_counts(df, args.value_counts, top_n=args.value_counts_n)
            print(f"\n=== 值频次统计: {args.value_counts} ===")
            _show(vc)
        if args.corr:
            print("\n=== 相关系数矩阵 ===")
            _show(EP.correlation(df), max_rows=50)
        if args.unique:
            uv = EP.unique_values(df, args.unique)
            print(f"\n=== 唯一值: {args.unique} ({len(uv)} 个) ===")
            _show(uv, max_rows=200)
        if args.nulls:
            print("\n=== 空值汇总 ===")
            _show(EP.null_summary(df))
        if args.outliers:
            odf = EP.detect_outliers(df, args.outliers, method=args.outliers_method)
            print(f"\n=== 异常值: {args.outliers} ({len(odf)} 行) ===")
            _show(odf)
        if args.output:
            _write_file(df, args.output)

    elif args.cmd == "convert":
        df = EP.read(args.input, sheet_name=args.sheet)
        _write_file(df, args.output)

    elif args.cmd == "sample":
        df = EP.read(args.input, sheet_name=args.sheet)
        df = EP.sample(df, n=args.n)
        _write_file(df, args.output)


# Python 的程序入口: 只有直接运行此脚本时才执行 main()
# 等价于 Java 的 public static void main(String[] args) { new CLI().run(args); }
if __name__ == "__main__":
    main()
