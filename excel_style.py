"""Excel styling shared with data2excel/src/data2excel.py, without the Qt GUI."""
import os
import xlwings as xw
from chart_config import DEFAULT_STYLE, resolve_axis_scale


class ExcelStyle:
    # 字体大小配置
    TITLE_FONT_SIZE = 28    # 标题字体大小
    AXIS_FONT_SIZE = 18     # 轴字体大小
    AXIS_TITLE_FONT_SIZE = 18  # 轴标题字体大小
    LEGEND_FONT_SIZE = 18   # 图例字体大小
    ANNOTATION_FONT_SIZE = 40  # 标注字体大小
    MAIN_TITLE_FONT_SIZE = 40  # 主标题字体大小
    LABEL_FONT_SIZE = 28    # 标签字体大小

    # 图表样式配置
    LINE_WEIGHT = 1.5              # 线宽
    CHART_BORDER_COLOR = 14277081  # 图表边框颜色
    GRID_COLOR = 14277081          # 网格线颜色
    GRID_WEIGHT = 0.75             # 网格线粗细
    AXIS_WEIGHT = 1.5              # 坐标轴线粗细
    ANNOTATION_LINE_WEIGHT = 2.5   # 标注线粗细

    def hexColor2Int(self, color):
        """
        将十六进制颜色值转换为整数

        Args:
            color: 十六进制颜色字符串，如'#FF0000'

        Returns:
            int: 对应的整数颜色值
        """
        return xw.utils.rgb_to_int(xw.utils.hex_to_rgb(color))

    def set_office_theme_colors(self, wb):
        """ 设置sheet的默认配色 """
        try:
            theme_path = os.path.abspath(os.path.join(wb.app.api.Path, r"..\Document Themes 16\Theme Colors\Office 2013 - 2022.xml"))
            wb.api.Theme.ThemeColorScheme.Load(theme_path)
        except:
            pass

    def _safe_hex_to_int(self, color, fallback=None):
        if color is None:
            return fallback
        if isinstance(color, int):
            return color
        text = str(color).strip()
        if not text:
            return fallback
        try:
            return self.hexColor2Int(text)
        except Exception:
            return fallback

    def _apply_axis_scale(self, axis_obj, scale_result, major_unit=None, minor_unit=None, reverse=False, number_format=""):
        if isinstance(scale_result, dict):
            if scale_result.get("min") is not None:
                axis_obj.MinimumScale = float(scale_result["min"])
            if scale_result.get("max") is not None:
                axis_obj.MaximumScale = float(scale_result["max"])
        if major_unit is not None:
            axis_obj.MajorUnit = float(major_unit)
        if minor_unit is not None:
            axis_obj.MinorUnit = float(minor_unit)
        if reverse:
            axis_obj.ReversePlotOrder = True
        if number_format:
            axis_obj.TickLabels.NumberFormatLocal = number_format

    def _configure_chart_appearance(self,
                                    chartApi,
                                    chart_title,
                                    ytitle,
                                    temp_index,
                                    wb,
                                    sheetnames,
                                    rng_lcol,
                                    title_font_size=None,
                                    chart_cfg=None,
                                    default_ytitle=None,
                                    ):
        """
        配置图表外观样式

        Args:
            chartApi: 图表API对象
            chart_title: 图表标题
            ytitle: Y轴标题
            temp_index: 温度数据索引
            wb: Excel工作簿对象
            sheetnames: 工作表名称列表
            rng_lcol: 血糖数据列索引
            title_font_size: 可选标题字号覆盖
            chart_cfg: 规范化后的单图配置
            default_ytitle: 未覆盖前的默认主Y轴标题（用于决定默认次刻度）
        """
        chart_cfg = chart_cfg or {}
        style_cfg = chart_cfg.get("style") or DEFAULT_STYLE
        x_axis_cfg = chart_cfg.get("x_axis") or {}
        y_axis_cfg = chart_cfg.get("y_axis") or {}
        secondary_axis_cfg = chart_cfg.get("secondary_axis") or {}
        legend_cfg = chart_cfg.get("legend") or DEFAULT_STYLE["legend"]

        font_name = str(style_cfg.get("font_name") or "Calibri")
        resolved_title_font_size = float(
            title_font_size if title_font_size is not None else style_cfg.get("title_font_size", self.TITLE_FONT_SIZE)
        )
        axis_font_size = float(style_cfg.get("axis_font_size", self.AXIS_FONT_SIZE))
        axis_title_font_size = float(style_cfg.get("axis_title_font_size", self.AXIS_TITLE_FONT_SIZE))
        legend_font_size = float(style_cfg.get("legend_font_size", self.LEGEND_FONT_SIZE - 1))
        line_weight = float(style_cfg.get("line_weight", self.LINE_WEIGHT))
        axis_weight = float(style_cfg.get("axis_weight", self.AXIS_WEIGHT))
        grid_weight = float(style_cfg.get("grid_weight", self.GRID_WEIGHT))
        border_color = self._safe_hex_to_int(style_cfg.get("border_color"), self.CHART_BORDER_COLOR)
        grid_color = self._safe_hex_to_int(style_cfg.get("grid_color"), self.GRID_COLOR)

        # 图表整体样式
        chartApi.ChartArea.Format.Line.ForeColor.RGB = border_color

        # 坐标轴格式
        x_axis = chartApi.Axes(1)
        y_axis = chartApi.Axes(2, 1)
        sec_axis = chartApi.Axes(2, 2) if int(temp_index) != 0 else None
        active_axes = (x_axis, y_axis, sec_axis) if sec_axis is not None else (x_axis, y_axis)

        x_axis.MajorTickMark = xw.constants.Constants.xlCross
        x_axis.Format.Line.Weight = axis_weight
        x_axis.Format.Line.ForeColor.RGB = 0
        y_axis.MajorTickMark = xw.constants.Constants.xlInside
        if sec_axis is not None:
            sec_axis.MajorTickMark = xw.constants.Constants.xlInside

        base_ytitle = default_ytitle if default_ytitle is not None else ytitle
        y_minor_unit = y_axis_cfg.get("minor_unit")
        if y_minor_unit is None:
            y_minor_unit = 0.001 if base_ytitle == 'ΔAd' else 0.01
        self._apply_axis_scale(
            y_axis,
            resolve_axis_scale(y_axis_cfg.get("scale")),
            major_unit=y_axis_cfg.get("major_unit"),
            minor_unit=y_minor_unit,
            reverse=bool(y_axis_cfg.get("reverse", False)),
            number_format=y_axis_cfg.get("number_format", ""),
        )

        def set_axis_title(axis_obj, text):
            axis_obj.HasTitle = True
            axis_obj.AxisTitle.Characters.Text = text
            title_font = axis_obj.AxisTitle.Format.TextFrame2.TextRange.Font
            title_font.Name = font_name
            title_font.Size = axis_title_font_size
            title_font.Bold = 1

        # X轴格式与标题
        x_axis.TickLabels.NumberFormatLocal = x_axis_cfg.get("number_format") or "h:mm;@"
        x_title = x_axis_cfg.get("title") or ""
        if x_title:
            set_axis_title(x_axis, x_title)

        # 网格线
        chartApi.SetElement(334)  # 主要网格线
        chartApi.SetElement(330)  # 次要网格线
        for axis_obj in (x_axis, chartApi.Axes(2)):
            axis_obj.MajorGridlines.Format.Line.ForeColor.RGB = grid_color
            axis_obj.MajorGridlines.Format.Line.Weight = grid_weight

        # 图表标题
        chartApi.SetElement(2)
        chartApi.ChartTitle.Format.TextFrame2.TextRange.Characters.Text = chart_title
        chartApi.ChartTitle.Format.TextFrame2.TextRange.Font.Name = font_name
        chartApi.ChartTitle.Format.TextFrame2.TextRange.Characters.Font.Size = resolved_title_font_size
        chartApi.ChartTitle.Format.TextFrame2.TextRange.Characters.Font.Bold = 1

        # 主/副Y轴标题
        set_axis_title(y_axis, ytitle)
        if sec_axis is not None:
            sec_title = (
                secondary_axis_cfg.get("title")
                or ('ΔAd' if temp_index == -1 else wb.sheets[sheetnames[7]].range(1, int(temp_index)).value)
            )
            set_axis_title(sec_axis, sec_title)

        # 坐标轴字体
        for axis_obj in active_axes:
            axis_obj.TickLabels.Font.Size = axis_font_size
            axis_obj.TickLabels.Font.Bold = 1

        # 图表元素设置完成后，显式显示主、副 Y 轴线，不依赖 Excel 主题的默认线型。
        for group in ((1, 2) if sec_axis is not None else (1,)):
            line = chartApi.Axes(2, group).Format.Line
            line.Visible = -1  # msoTrue
            line.ForeColor.RGB = 0
            line.Weight = axis_weight

        # 图例
        if legend_cfg.get("show", True):
            chartApi.Legend.Format.TextFrame2.TextRange.Font.Size = legend_font_size
            chartApi.Legend.Format.TextFrame2.TextRange.Font.Bold = 1

        # 统一设置线宽
        series_count = chartApi.SeriesCollection().Count
        for count in range(1, series_count + 1):
            chartApi.FullSeriesCollection(count).Format.Line.Weight = line_weight
