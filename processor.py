"""
Excel 数据处理引擎 — 读取、清洗、转换、分析、导出。

=============================================================================
Python vs Java 快速入门 (写给 Java 开发者)
=============================================================================

【类型系统】
  - Python 是动态类型：变量无需声明类型，运行时确定
    Java:   String name = "hello";
    Python: name = "hello"
  - 本文件中的类型注解 (如 df: pd.DataFrame) 只是提示，不强制检查
    相当于 Java 的 @Nullable / @NotNull 注解，而非真正的类型约束

【方法定义】
  - @staticmethod  = Java 的 static 方法，无需实例化即可调用
  - 方法的第一个参数没有类型限制，名称任意
  - 没有 public/private/protected 关键字，约定 _ 前缀表示"内部使用"
    Java:   public static void foo(String x) { }
    Python: @staticmethod
            def foo(x: str) -> None: ...

【None vs null】
  - Python 的 None 等价于 Java 的 null

【Optional[T] = Java 的 @Nullable T】
  - Optional[str] 表示这个参数可以是 str 或 None

【f-string 字符串插值 = Java 的 String.format 或 "..." + var】
  - f"Hello {name}"  等价于  "Hello " + name

【布尔运算】
  - Java:  &&   ||   !
  - Python: and  or   not

【列表推导式 = Java Stream.map().collect()】
  - [x.strip() for x in items]  等价于 items.stream().map(String::strip).toList()

【None vs 空序列】
  - 判断空值：if x is None   (Java: if (x == null))
  - 判断空列表：if not items  (Java: if (items.isEmpty()))

【import 方式不同】
  - Java:  import java.util.List;
  - Python: from typing import List  或  import pandas as pd (别名)
=============================================================================
"""
import pandas as pd  # 等价于 Java: import com.pandas.*; 但 as pd 起了别名
import numpy as np
from pathlib import Path  # 等价于 Java: import java.nio.file.Path;
from typing import Optional, Union, List, Dict, Any  # 类型提示，类似 Java 泛型
import warnings

# 忽略 pandas 的警告信息 (等价于 Java: @SuppressWarnings)
warnings.filterwarnings("ignore", category=UserWarning)


class ExcelProcessor:
    """
    Excel/CSV 数据处理核心引擎。
    所有方法都是 @staticmethod (等价于 Java static 方法)，
    因此不需要 new ExcelProcessor()，直接 ExcelProcessor.read(...) 调用。
    """

    # =========================================================================
    # 读取数据
    # =========================================================================

    @staticmethod
    def read(filepath: str, sheet_name: Union[str, int, None] = 0,
             columns: Optional[List[str]] = None, nrows: Optional[int] = None,
             skiprows: Optional[int] = None) -> pd.DataFrame:
        """
        读取文件返回 DataFrame (DataFrame 类似 Java 的 ResultSet 或内存数据表)。

        参数说明：
          filepath:   文件路径 (xlsx / xls / csv / tsv)
          sheet_name: sheet名或索引，默认第一个sheet。None 表示全部sheet
          columns:    需要读取的列名列表，None 表示全部列
          nrows:      读取前 N 行
          skiprows:   跳过前 N 行
        """
        # Path(filepath) — Python 没有 new 关键字，直接"类名(...)"就是构造
        path = Path(filepath)
        # .suffix 获取文件后缀 (.xlsx)，.lower() 转小写
        # Java: path.getExtension().toLowerCase()
        suffix = path.suffix.lower()

        if suffix == ".csv":
            # pd.read_csv() 读取 CSV。参数名=值 的写法类似 Java Builder 模式
            return pd.read_csv(filepath, usecols=columns, nrows=nrows, skiprows=skiprows)
        if suffix == ".tsv":
            # sep="\t" 指定分隔符为 Tab
            return pd.read_csv(filepath, sep="\t", usecols=columns, nrows=nrows, skiprows=skiprows)
        # else: 读取 Excel (xlsx/xls)
        return pd.read_excel(filepath, sheet_name=sheet_name, usecols=columns,
                             nrows=nrows, skiprows=skiprows)

    @staticmethod
    def read_sheets(filepath: str) -> Dict[str, pd.DataFrame]:
        """
        读取 Excel 全部 Sheet，返回 {sheet名: DataFrame} 字典。
        Dict[str, pd.DataFrame]  ≈  Java Map<String, DataFrame>
        """
        xl = pd.ExcelFile(filepath)
        # 字典推导式: {key: value for item in collection}
        # Java: sheetNames.stream().collect(Collectors.toMap(n -> n, n -> xl.parse(n)))
        return {name: xl.parse(name) for name in xl.sheet_names}

    @staticmethod
    def sheet_names(filepath: str) -> List[str]:
        """获取 Excel 文件中所有 Sheet 名称。"""
        return pd.ExcelFile(filepath).sheet_names

    # =========================================================================
    # 写入数据
    # =========================================================================

    @staticmethod
    def write(df: pd.DataFrame, filepath: str, sheet_name: str = "Sheet1",
              index: bool = False):
        """
        将 DataFrame 写入文件，根据后缀自动选择格式。

        index=False: 不写入行号列 (Java: 不导出 ResultSet 的 rowNum)
        """
        path = Path(filepath)
        # mkdir: 如果目录不存在则自动创建
        # exist_ok=True: 目录已存在不报错 (Java Files.createDirectories 也类似)
        path.parent.mkdir(parents=True, exist_ok=True)
        suffix = path.suffix.lower()

        if suffix == ".csv":
            df.to_csv(filepath, index=index)
        elif suffix == ".tsv":
            df.to_csv(filepath, sep="\t", index=index)
        else:
            # with ... as ...  =  Java try-with-resources，自动关闭资源
            # Java: try (ExcelWriter writer = new ExcelWriter(...)) { ... }
            with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=index)

    @staticmethod
    def write_sheets(sheets: Dict[str, pd.DataFrame], filepath: str, index: bool = False):
        """
        将多个 DataFrame 写入同一 Excel 文件的不同 Sheet。

        sheets: {"Sheet1名": df1, "Sheet2名": df2}
        类似 Java Map<String, DataFrame> 的遍历写入
        """
        with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
            for name, df in sheets.items():  # .items() = Java Map.entrySet()
                # Excel sheet名最长31个字符，[:31] 是切片截断
                df.to_excel(writer, sheet_name=str(name)[:31], index=index)

    # =========================================================================
    # 信息查看
    # =========================================================================

    @staticmethod
    def info(df: pd.DataFrame) -> Dict[str, Any]:
        """
        返回数据集的基本信息字典。
        Dict[str, Any] ≈ Java Map<String, Object>
        """
        return {
            "shape": df.shape,  # (行数, 列数) 元组，类似 Java record / Pair
            "columns": df.columns.tolist(),  # 列名列表
            "dtypes": {c: str(t) for c, t in df.dtypes.items()},  # 每列数据类型
            "memory_mb": round(df.memory_usage(deep=True).sum() / 1024 / 1024, 2),
            "null_counts": df.isnull().sum().to_dict(),  # 每列缺失值数量
            "null_pct": (df.isnull().mean() * 100).round(2).to_dict(),  # 缺失值百分比
            "preview_head": df.head(5).to_dict(orient="records"),  # 前5行预览
        }

    # =========================================================================
    # 数据清洗
    # =========================================================================

    @staticmethod
    def drop_duplicates(df: pd.DataFrame, subset: Optional[List[str]] = None,
                         keep: str = "first") -> pd.DataFrame:
        """
        删除重复行。

        subset: 按指定列判断重复 (Java: DISTINCT ON columns)
        keep:   "first" 保留第一条 / "last" 保留最后一条 / False 全删
        reset_index(drop=True): 删除行的同时重建索引 (类似重新给 rowNum 编号)
        """
        return df.drop_duplicates(subset=subset, keep=keep).reset_index(drop=True)

    @staticmethod
    def drop_na(df: pd.DataFrame, subset: Optional[List[str]] = None,
                how: str = "any") -> pd.DataFrame:
        """
        删除包含空值的行。

        how="any": 任意列有 NaN 就删 (Java: WHERE col1 IS NOT NULL AND col2 IS NOT NULL)
        how="all": 全部列都是 NaN 才删
        """
        return df.dropna(subset=subset, how=how).reset_index(drop=True)

    @staticmethod
    def fill_na(df: pd.DataFrame, value: Any = "",
                columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        填充空值。

        value=0 或 "" 或 "未知" 等
        columns=None 表示填充所有列
        """
        # df.copy() 是浅拷贝，避免修改原 DataFrame
        # 类似 Java: new ArrayList<>(original)
        df = df.copy()
        # columns or df.columns: 如果 columns 为 None/空，则用 df.columns
        # 这是 Python 的短路求值: None or default = default
        target = columns or df.columns
        for c in target:
            if c in df.columns:  # 确认列存在
                df[c] = df[c].fillna(value)  # fillna 替换 NaN
        return df

    @staticmethod
    def strip_str(df: pd.DataFrame, columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        去除字符串首尾空白。
        类似 Java: s.trim()，但批量作用于整列。
        """
        df = df.copy()
        # select_dtypes(include=["object"]): 筛选出字符串类型的列
        # 等价于 Java: df.getColumns().stream().filter(c -> c.type == String).toList()
        targets = columns or df.select_dtypes(include=["object"]).columns
        for c in targets:
            if c in df.columns:
                # .astype(str) 转字符串，.str.strip() 去除两边空白
                # .str 是 pandas 提供的字符串访问器，类似 Java 的 StringUtils
                df[c] = df[c].astype(str).str.strip()
        return df

    @staticmethod
    def clean_column_names(df: pd.DataFrame) -> pd.DataFrame:
        """
        规范化列名：去空白、空格转下划线。
        比如 "员工 姓名" → "员工_姓名"
        """
        df = df.copy()
        # 列表推导式 (重点语法！等价于 Java Stream.map):
        # [处理(c) for c in 列表 if 条件]
        # Java: df.columns.stream().map(c -> c.trim().replace(" ", "_")).toList()
        df.columns = [
            str(c).strip().replace(" ", "_").replace("\n", "_")
            for c in df.columns
        ]
        return df

    # =========================================================================
    # 数据筛选 (等价于 SQL WHERE 子句的各种变体)
    # =========================================================================

    @staticmethod
    def filter_eq(df: pd.DataFrame, column: str, value: Any) -> pd.DataFrame:
        """等于 ( == )。SQL: WHERE column = value"""
        # df[df[col] == value] — pandas 布尔索引
        # df[col] == value 返回一个 True/False 的 Series，再用它过滤行
        return df[df[column] == value].reset_index(drop=True)

    @staticmethod
    def filter_ne(df: pd.DataFrame, column: str, value: Any) -> pd.DataFrame:
        """不等于 ( != )。SQL: WHERE column != value"""
        return df[df[column] != value].reset_index(drop=True)

    @staticmethod
    def filter_gt(df: pd.DataFrame, column: str, value: float) -> pd.DataFrame:
        """大于 ( > )。SQL: WHERE column > value"""
        return df[df[column] > value].reset_index(drop=True)

    @staticmethod
    def filter_ge(df: pd.DataFrame, column: str, value: float) -> pd.DataFrame:
        """大于等于 ( >= )。SQL: WHERE column >= value"""
        return df[df[column] >= value].reset_index(drop=True)

    @staticmethod
    def filter_lt(df: pd.DataFrame, column: str, value: float) -> pd.DataFrame:
        """小于 ( < )。SQL: WHERE column < value"""
        return df[df[column] < value].reset_index(drop=True)

    @staticmethod
    def filter_le(df: pd.DataFrame, column: str, value: float) -> pd.DataFrame:
        """小于等于 ( <= )。SQL: WHERE column <= value"""
        return df[df[column] <= value].reset_index(drop=True)

    @staticmethod
    def filter_contains(df: pd.DataFrame, column: str, value: str,
                        case: bool = True) -> pd.DataFrame:
        """
        包含子字符串。SQL: WHERE column LIKE '%value%'
        case=True 区分大小写，na=False 表示 NaN 不算匹配
        """
        return df[df[column].astype(str).str.contains(value, case=case, na=False)] \
            .reset_index(drop=True)
        # 反斜杠 \ 是 Python 的续行符，允许一行代码跨多行 (只是一种风格选择)

    @staticmethod
    def filter_not_contains(df: pd.DataFrame, column: str, value: str,
                            case: bool = True) -> pd.DataFrame:
        """
        不包含子字符串。SQL: WHERE column NOT LIKE '%value%'
        ~ 是 pandas 的取反操作符 (等价于 Java 的 !)
        """
        return df[~df[column].astype(str).str.contains(value, case=case, na=False)] \
            .reset_index(drop=True)

    @staticmethod
    def filter_between(df: pd.DataFrame, column: str, low: float,
                       high: float) -> pd.DataFrame:
        """区间筛选。SQL: WHERE column BETWEEN low AND high"""
        return df[df[column].between(low, high)].reset_index(drop=True)

    @staticmethod
    def filter_in(df: pd.DataFrame, column: str, values: List[Any]) -> pd.DataFrame:
        """属于列表。SQL: WHERE column IN (v1, v2, v3)"""
        return df[df[column].isin(values)].reset_index(drop=True)

    @staticmethod
    def filter_not_in(df: pd.DataFrame, column: str, values: List[Any]) -> pd.DataFrame:
        """不属于列表。SQL: WHERE column NOT IN (v1, v2, v3)"""
        return df[~df[column].isin(values)].reset_index(drop=True)

    @staticmethod
    def filter_isna(df: pd.DataFrame, column: str) -> pd.DataFrame:
        """为空。SQL: WHERE column IS NULL"""
        return df[df[column].isna()].reset_index(drop=True)

    @staticmethod
    def filter_notna(df: pd.DataFrame, column: str) -> pd.DataFrame:
        """非空。SQL: WHERE column IS NOT NULL"""
        return df[df[column].notna()].reset_index(drop=True)

    @staticmethod
    def filter_by_regex(df: pd.DataFrame, column: str, pattern: str) -> pd.DataFrame:
        """正则匹配。SQL: WHERE column REGEXP pattern"""
        return df[df[column].astype(str).str.match(pattern, na=False)] \
            .reset_index(drop=True)

    @staticmethod
    def filter_by_index(df: pd.DataFrame, start: int = 0,
                        end: Optional[int] = None) -> pd.DataFrame:
        """
        按行号范围截取。

        iloc[start:end] 是 Python 切片语法:
          df.iloc[0:10]  → 取第0到第9行 (前闭后开，与 Java substring 一致)
          df.iloc[5:]    → 从第5行到末尾
        """
        if end is None:
            return df.iloc[start:].reset_index(drop=True)
        return df.iloc[start:end].reset_index(drop=True)

    @staticmethod
    def filter_columns(df: pd.DataFrame,
                       columns: List[str]) -> pd.DataFrame:
        """
        只保留指定列。SQL: SELECT col1, col2 FROM df

        列表推导 + if 过滤：只保留实际存在的列，避免 KeyError
        """
        return df[[c for c in columns if c in df.columns]]

    @staticmethod
    def sample(df: pd.DataFrame, n: int = 10, random_state: int = 42) -> pd.DataFrame:
        """
        随机抽样 N 行。
        random_state 是随机种子，确保每次抽样的结果一样 (Java Random 的 seed 同理)
        min(n, len(df)): 如果要抽的数比总数还大，就取全部
        """
        return df.sample(n=min(n, len(df)), random_state=random_state).reset_index(drop=True)

    # =========================================================================
    # 排序
    # =========================================================================

    @staticmethod
    def sort(df: pd.DataFrame, by: Union[str, List[str]],
             ascending: Union[bool, List[bool]] = True) -> pd.DataFrame:
        """
        排序。SQL: ORDER BY col1 ASC, col2 DESC

        by: 排序列名，多个列用列表
        ascending: True=升序 / False=降序，也可以传列表 [True, False]
        """
        return df.sort_values(by=by, ascending=ascending).reset_index(drop=True)

    # =========================================================================
    # 列变换
    # =========================================================================

    @staticmethod
    def add_column(df: pd.DataFrame, name: str, value: Any) -> pd.DataFrame:
        """
        添加新列。

        df[name] = value    如果列不存在则创建，存在则覆盖
        这种直接赋值的方式在 Java 中通常需要 addColumn() 方法
        value 可以是常量，也可以是 list/Series
        """
        df = df.copy()
        df[name] = value
        return df

    @staticmethod
    def add_index_column(df: pd.DataFrame, name: str = "row_id",
                         start: int = 1) -> pd.DataFrame:
        """
        添加序号列。

        range(start, start + N) 生成从 start 开始的 N 个递增整数
        Java: IntStream.range(start, start + N).boxed().toList()
        """
        df = df.copy()
        df[name] = range(start, start + len(df))
        return df

    @staticmethod
    def drop_column(df: pd.DataFrame, columns: List[str]) -> pd.DataFrame:
        """
        删除列。

        errors="ignore": 如果要删的列不存在也不报错，类似 Java 的 silent ignore
        列表推导 [c for c in columns if c in df.columns] 再次确保安全
        """
        return df.drop(columns=[c for c in columns if c in df.columns], errors="ignore")

    @staticmethod
    def rename_column(df: pd.DataFrame, mapping: Dict[str, str]) -> pd.DataFrame:
        """
        重命名列。mapping = {"旧名": "新名", "old": "new"}
        类似 Java Map<String, String> 的映射
        """
        return df.rename(columns=mapping)

    @staticmethod
    def reorder_columns(df: pd.DataFrame, order: List[str]) -> pd.DataFrame:
        """
        按指定顺序重新排列列。

        比如 order = ["姓名", "部门", "工资"]
        不在 order 中的列会追加到末尾
        """
        # 先取存在的 + 再取剩余的
        # Python 的 list1 + list2 是列表拼接 (Java: Stream.concat)
        existing = [c for c in order if c in df.columns]
        remaining = [c for c in df.columns if c not in existing]
        return df[existing + remaining]

    @staticmethod
    def convert_type(df: pd.DataFrame, column: str,
                     dtype: str) -> pd.DataFrame:
        """
        转换列的数据类型。

        支持: int / float / str / datetime / category / bool

        errors="coerce": 无法转换的值变成 NaN，而不是抛异常
        类似 Java: try { parseDouble(s); } catch (NumberFormatException e) { return null; }
        """
        df = df.copy()
        # 字典映射 (等价于 Java Map.of / switch 表达式)
        type_map = {
            "int": "Int64", "float": "float64", "str": "str",
            "datetime": "datetime64[ns]", "category": "category", "bool": "bool",
        }
        # dict.get(key, default): 取 key 的值，不存在则返回 default
        # 等价于 Java: map.getOrDefault(dtype, dtype)
        target = type_map.get(dtype, dtype)

        if dtype == "datetime":
            # pd.to_datetime() 将字符串转日期
            df[column] = pd.to_datetime(df[column], errors="coerce")
        elif dtype == "bool":
            # 布尔转换：支持 true/false, 1/0, yes/no 多种写法
            # lambda 是 Python 的匿名函数 === Java 的箭头函数 () -> {}
            df[column] = df[column].astype(str).str.lower().map(
                {"true": True, "1": True, "yes": True, "false": False, "0": False, "no": False}
            ).astype("boolean")
        elif dtype == "int":
            # pd.to_numeric(): 字符串转数字，类似 Java Double.parseDouble
            df[column] = pd.to_numeric(df[column], errors="coerce").astype("Int64")
        elif dtype == "float":
            df[column] = pd.to_numeric(df[column], errors="coerce")
        else:
            df[column] = df[column].astype(target)
        return df

    @staticmethod
    def apply_formula(df: pd.DataFrame, name: str, expression: str) -> pd.DataFrame:
        """
        通过表达式计算新列。

        expression 字符串如: "A + B * 2"、"price * quantity"
        df.eval() 将列名作为变量计算，类似 SQL: SELECT A + B*2 AS name FROM df
        """
        df = df.copy()
        df[name] = df.eval(expression, engine="python")
        return df

    @staticmethod
    def replace_values(df: pd.DataFrame, column: str, old: Any,
                       new: Any) -> pd.DataFrame:
        """
        替换列中的值。
        SQL: UPDATE df SET column = 'new' WHERE column = 'old'
        """
        df = df.copy()
        df[column] = df[column].replace(old, new)
        return df

    # =========================================================================
    # 合并 / 关联 (等价于 SQL JOIN)
    # =========================================================================

    @staticmethod
    def concat(dfs: List[pd.DataFrame], axis: int = 0) -> pd.DataFrame:
        """
        纵向/横向拼接多个 DataFrame。

        axis=0: 纵向追加 (类似 SQL UNION ALL)
        axis=1: 横向拼接 (类似 SQL JOIN ... ON row_number)
        """
        return pd.concat(dfs, axis=axis, ignore_index=(axis == 0)).reset_index(drop=True)

    @staticmethod
    def merge(left: pd.DataFrame, right: pd.DataFrame, on: Optional[str] = None,
              left_on: Optional[str] = None, right_on: Optional[str] = None,
              how: str = "inner") -> pd.DataFrame:
        """
        SQL JOIN。

        how: "inner" (内连接) / "left" (左连接) / "right" (右连接) / "outer" (全外连接)
        等价于 SQL:
          SELECT * FROM left JOIN right ON left.key = right.key
        """
        return pd.merge(left, right, on=on, left_on=left_on, right_on=right_on,
                        how=how).reset_index(drop=True)

    @staticmethod
    def vlookup(df: pd.DataFrame, lookup_df: pd.DataFrame, key: str,
                lookup_key: str, value_col: str, default: Any = None) -> pd.DataFrame:
        """
        模拟 Excel VLOOKUP。
        从 lookup_df 中根据 key 匹配取值，写入 df。

        参数说明：
          key:        主表中的关联列
          lookup_key: 查找表中的关联列
          value_col:  要获取的值的列名
          default:    未匹配时的默认值

        等价于 SQL:
          SELECT df.*, lookup.value_col
          FROM df LEFT JOIN lookup ON df.key = lookup.lookup_key
        """
        # 先对查找表按 key 去重，确保一对一匹配
        lookup = lookup_df[[lookup_key, value_col]].drop_duplicates(subset=lookup_key)
        # left join
        result = df.merge(lookup, left_on=key, right_on=lookup_key, how="left")
        result = result.drop(columns=[lookup_key], errors="ignore")
        if default is not None:
            result[value_col] = result[value_col].fillna(default)
        return result.reset_index(drop=True)

    # =========================================================================
    # 分组聚合 (等价于 SQL GROUP BY)
    # =========================================================================

    @staticmethod
    def groupby(df: pd.DataFrame, by: Union[str, List[str]], target: str,
                agg: str = "sum") -> pd.DataFrame:
        """
        分组聚合。SQL: SELECT by, SUM(target) FROM df GROUP BY by

        agg 取值: sum(求和) / mean(均值) / count(计数) /
                  min / max / std(标准差) / median(中位数) / nunique(去重计数)

        as_index=False: by 列保留为普通列而非索引，方便后续操作
        """
        return df.groupby(by, as_index=False)[target].agg(agg).reset_index(drop=True)

    @staticmethod
    def groupby_multi(df: pd.DataFrame, by: Union[str, List[str]],
                      agg_map: Dict[str, Union[str, List[str]]]) -> pd.DataFrame:
        """
        多列多聚合。agg_map 格式:
          {"工资": "sum", "年龄": ["mean", "std"]}
        SQL: SELECT by, SUM(工资), AVG(年龄), STDDEV(年龄) FROM df GROUP BY by
        """
        return df.groupby(by, as_index=False).agg(agg_map).reset_index(drop=True)

    @staticmethod
    def pivot_table(df: pd.DataFrame, index: Union[str, List[str]],
                    columns: Optional[Union[str, List[str]]] = None,
                    values: Optional[Union[str, List[str]]] = None,
                    aggfunc: str = "mean", fill_value: Any = 0) -> pd.DataFrame:
        """
        数据透视表 (类似 Excel 的透视表)。

        index:   行标签 (分组字段)
        columns: 列标签 (展开字段)
        values:  值字段
        aggfunc: 聚合函数 (sum/mean/count/...)
        """
        return pd.pivot_table(df, index=index, columns=columns, values=values,
                              aggfunc=aggfunc, fill_value=fill_value).reset_index()

    @staticmethod
    def crosstab(df: pd.DataFrame, index: str, columns: str,
                 values: Optional[str] = None, aggfunc: str = "count") -> pd.DataFrame:
        """交叉表 (频数统计)，类似 SQL 的交叉统计。"""
        if values:
            return pd.crosstab(df[index], df[columns], values=df[values],
                               aggfunc=aggfunc).reset_index()
        return pd.crosstab(df[index], df[columns]).reset_index()

    # =========================================================================
    # 统计分析
    # =========================================================================

    @staticmethod
    def describe(df: pd.DataFrame, percentiles: List[float] = None) -> pd.DataFrame:
        """
        描述性统计，输出 count/mean/std/min/25%/50%/75%/max。
        类似 Java 中调用 DescriptiveStatistics 一次性获取全部统计。
        """
        # 默认参数值的陷阱: 不能用 percentiles=[] 作为默认值，
        # 因为 Python 的默认参数在函数定义时只评估一次 (Java 每次调用都重新评估)
        # 所以用 None 做默认值，函数体内再赋值
        p = percentiles or [0.25, 0.5, 0.75]
        return df.describe(percentiles=p, include="all")

    @staticmethod
    def value_counts(df: pd.DataFrame, column: str, normalize: bool = False,
                     top_n: Optional[int] = None) -> pd.DataFrame:
        """
        值频率统计。SQL: SELECT column, COUNT(*) FROM df GROUP BY column ORDER BY COUNT(*) DESC

        normalize=True 时返回占比，类似 Java 频率分布 / 概率
        top_n: 只返回前 N 条 (类似 SQL LIMIT)
        """
        vc = df[column].value_counts(normalize=normalize).reset_index()
        # Python 的三元表达式: A if condition else B
        # Java: normalize ? "proportion" : "count"
        vc.columns = [column, "proportion" if normalize else "count"]
        if top_n:
            vc = vc.head(top_n)
        return vc

    @staticmethod
    def correlation(df: pd.DataFrame, method: str = "pearson") -> pd.DataFrame:
        """
        相关系数矩阵。

        select_dtypes(include=[np.number]): 只选数值列
        因为相关系数只能对数值计算
        """
        numeric = df.select_dtypes(include=[np.number])
        return numeric.corr(method=method)

    @staticmethod
    def unique_values(df: pd.DataFrame, column: str) -> pd.DataFrame:
        """
        获取列的所有唯一值 (去重排序)。
        SQL: SELECT DISTINCT column FROM df ORDER BY column
        """
        # dropna() 剔除 NaN，unique() 获取唯一值，sorted() 排序
        uniq = sorted(df[column].dropna().unique())
        # {column: uniq} 是字典字面量，构造单列 DataFrame
        return pd.DataFrame({column: uniq})

    @staticmethod
    def null_summary(df: pd.DataFrame) -> pd.DataFrame:
        """生成每列的空值汇总表。"""
        summary = pd.DataFrame({
            "column": df.columns,
            "non_null": df.notnull().sum().values,
            "null": df.isnull().sum().values,
            "null_pct": (df.isnull().mean() * 100).round(2).values,
        })
        return summary

    @staticmethod
    def detect_outliers(df: pd.DataFrame, column: str,
                        method: str = "iqr") -> pd.DataFrame:
        """
        检测异常值。

        IQR 方法 (四分位距): 低于 Q1-1.5*IQR 或高于 Q3+1.5*IQR 为异常
        z-score 方法: 超过 3 个标准差为异常
        """
        data = df[column].dropna()
        if method == "iqr":
            # quantile(0.25) = Q1, quantile(0.75) = Q3
            q1, q3 = data.quantile(0.25), data.quantile(0.75)
            iqr = q3 - q1
            lower, upper = q1 - 1.5 * iqr, q3 + 1.5 * iqr
            # | 是 pandas 的"或"运算符 (不能用 Python 的 or，因为那是用于布尔值的)
            # Java: df[(df[col] < lower) || (df[col] > upper)]
            return df[(df[column] < lower) | (df[column] > upper)].reset_index(drop=True)
        # z-score: (x - mean) / std，绝对值 > 3 为异常
        z = (data - data.mean()) / data.std()
        return df.loc[z.abs() > 3].reset_index(drop=True)

    # =========================================================================
    # 高级功能
    # =========================================================================

    @staticmethod
    def fill_na_by_group(df: pd.DataFrame, column: str, group_by: str,
                         method: str = "mean") -> pd.DataFrame:
        """
        按分组填充空值。

        比如: 同部门的员工，用部门平均工资填充缺失工资
        method: mean(均值) / median(中位数) / mode(众数)

        transform 将聚合结果广播回原始行数，类似 SQL 窗口函数:
          AVG(salary) OVER (PARTITION BY dept)
        lambda x: ... 是 Python 的匿名函数 (Java: x -> ...)
        getattr(obj, name) 是反射，等价于 Java: obj.getClass().getMethod(name).invoke(obj)
        """
        df = df.copy()
        if method == "mode":
            group_fill = df.groupby(group_by)[column].transform(
                lambda x: x.fillna(x.mode().iloc[0] if not x.mode().empty else x))
        else:
            group_fill = df.groupby(group_by)[column].transform(
                lambda x: x.fillna(getattr(x, method)()))
        df[column] = group_fill
        return df

    @staticmethod
    def dedupe_flexible(df: pd.DataFrame, subset: Optional[List[str]] = None,
                        keep: str = "first", case_insensitive: bool = False) -> pd.DataFrame:
        """
        灵活去重，支持忽略大小写。

        Python 注意: f"__temp_{c}__" 是 f-string，动态生成临时列名
        临时列用完即删，column.startswith() 检查前缀
        """
        if not case_insensitive or not subset:
            return ExcelProcessor.drop_duplicates(df, subset, keep)
        df = df.copy()
        temp_cols = []
        for c in (subset or []):
            # dtype == object 在 pandas 中通常表示字符串类型
            if df[c].dtype == object:
                temp = f"__dedupe_temp_{c}__"
                df[temp] = df[c].str.lower()  # 转小写后比较
                temp_cols.append(temp)
            else:
                temp_cols.append(c)
        df = df.drop_duplicates(subset=temp_cols, keep=keep)
        df = df.drop(columns=[c for c in temp_cols if c.startswith("__dedupe_temp_")])
        return df.reset_index(drop=True)

    @staticmethod
    def split_column(df: pd.DataFrame, column: str, delimiter: str = ",",
                     new_columns: Optional[List[str]] = None) -> pd.DataFrame:
        """
        拆分列：将一个字符串列按分隔符拆成多列。

        比如 "张三,30,技术部" → 姓名、年龄、部门三列
        expand=True: 拆分结果展开为多列而非列表
        enumerate: Python 内置函数，遍历时同时获取索引和值
          Java: for (int i = 0; i < list.size(); i++) { String item = list.get(i); }
        split.shape[1]: 拆分后的列数 (shape[0]=行数, shape[1]=列数)
        """
        df = df.copy()
        split = df[column].astype(str).str.split(delimiter, expand=True)
        if new_columns:
            for i, nc in enumerate(new_columns):
                df[nc] = split[i] if i < split.shape[1] else None
        else:
            for i in range(split.shape[1]):
                df[f"{column}_{i + 1}"] = split[i]
        return df

    @staticmethod
    def merge_columns(df: pd.DataFrame, columns: List[str], new_name: str,
                      delimiter: str = "") -> pd.DataFrame:
        """
        合并多列为单列。

        比如: 姓 + 名 → 姓名 (delimiter="")
             省 + 市 + 区 → 地址 (delimiter="-")

        .agg(delimiter.join, axis=1): 沿行方向用分隔符连接
        等价于 Java: String.join(delimiter, list)
        """
        df = df.copy()
        df[new_name] = df[columns].astype(str).agg(delimiter.join, axis=1)
        return df
