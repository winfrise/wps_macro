function 初始化文档排版() {
    let doc = Application.ActiveDocument;
    
    // 1. 页面设置 (A4纸张，标准论文页边距)
    let ps = doc.PageSetup;
    ps.TopMargin = 2.54 * 28.35;     // 上边距 2.54 cm
    ps.BottomMargin = 2.54 * 28.35;  // 下边距 2.54 cm
    ps.LeftMargin = 1.91 * 28.35;    // 左边距 3.17 cm
    ps.RightMargin = 1.91 * 28.35;   // 右边距 3.17 cm
    
    // 2. 正文样式设置 (通常为宋体小四，1.5倍行距)
    let normalStyle = doc.Styles("正文");
    normalStyle.Font.Name = "宋体";
    normalStyle.Font.NameFarEast = "宋体";
    normalStyle.Font.Size = 12;      // 小四号 = 12磅
    normalStyle.ParagraphFormat.LineSpacingRule = 1; // wdLineSpace1pt5 (1.5倍行距)
    normalStyle.ParagraphFormat.FirstLineIndent = 24;  // 首行缩进2字符(约24磅)
    
    // // 将正文样式应用到全文
    // doc.Content.Style = normalStyle;
    
    FormatAllTitle(doc);

    // 5. 表格格式化处理
    FormatAllTables(doc);
    
    alert("论文基础排版（含表格）已完成！");
}

function FormatAllTitle(doc) {
    // 1. 定义各级标题的标准配置 (根据你的截图，使用中文名称)
    const titleConfigs = [
        { name: "标题 1", size: 22, bold: true, align: 1 }, // 二号/小二，居中
        { name: "标题 2", size: 16, bold: true, align: 0 }, // 三号/小三，左对齐
        { name: "标题 3", size: 14, bold: true, align: 0 }  // 四号，左对齐
    ];

    // 2. 第一步：更新样式库本身的定义 (防止新建时出错)
    titleConfigs.forEach(cfg => {
        try {
            let style = doc.Styles.Item(cfg.name);
            // 清除原有格式干扰
            style.Font.NameFarEast = "黑体";
            style.Font.Name = "Arial"; // 英文字体
            style.Font.Size = cfg.size;
            style.Font.Bold = cfg.bold;
            style.ParagraphFormat.Alignment = cfg.align;
            style.ParagraphFormat.LineSpacingRule = 0; // 单倍行距(可选)
        } catch(e) {
            console.log("未找到样式：" + cfg.name);
        }
    });

}

// 新增：表格格式化函数
function FormatAllTables(doc) {
    if (doc.Tables.Count === 0) return; // 如果没有表格则跳过
    
    for (let i = 1; i <= doc.Tables.Count; i++) {
        let table = doc.Tables.Item(i);
        
        // 5.1 设置表格宽度为100%并居中
        table.PreferredWidthType = 2; // wdPreferredWidthPercent
        table.PreferredWidth = 100;
        table.Rows.Alignment = 1;     // wdAlignRowCenter (表格整体居中)
        
        // 5.2 统一设置表格描边 (0.5磅黑色单实线)
        let borders = table.Borders;
        borders.OutsideLineStyle = 1; // wdLineStyleSingle
        borders.InsideLineStyle = 1;
        borders.OutsideLineWidth = 4; // wdLineWidth050pt
        borders.InsideLineWidth = 4;
        borders.OutsideColor = 0;     // wdColorBlack
        borders.InsideColor = 0;
        
        // 5.3 设置全表默认对齐方式 (水平左对齐 + 垂直居中)
        table.Range.ParagraphFormat.Alignment = 0; // wdAlignParagraphLeft
        table.Range.Cells.VerticalAlignment = 1;   // wdCellAlignVerticalCenter
        
        if (table.Rows.Count >= 1) {
            try {
                // 获取整个表格的范围
                let tableRange = table.Range;
                // 获取第一行的范围（Start 是表格起始点，End 是第一行结束点）
                // 注意：这在有复杂合并时也可能不准，但在大多数论文三线表中有效
                let row1Range = table.Rows.Item(1).Range;

                // 设置整行段落格式
                row1Range.ParagraphFormat.Alignment = 1; // 水平居中

                // 遍历该行内的所有单元格设置垂直对齐和颜色
                // 使用 row1Range.Cells 而不是 table.Rows...Cells
                let cells = row1Range.Cells;
                for (let i = 1; i <= cells.Count; i++) {
                    let c = cells.Item(i);
                    c.VerticalAlignment = 1; // 垂直居中
                    c.Shading.BackgroundPatternColor = 15132390; // 浅灰背景
                    c.Range.Font.Bold = true;
                }

            } catch (err) {
                // 捕获错误并打印，防止宏停止运行
                console.log("表格第一行格式化失败，可能是由于复杂的单元格合并：" + err.message);
            }
        }
    }
}