function 初始化标题样式() {
    let doc = Application.ActiveDocument;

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

    alert("标题样式修复完成！");
}