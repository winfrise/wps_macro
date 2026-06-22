function 导出样式列表到文档() {
    let doc = Application.ActiveDocument;
    let outputText = "当前文档共有 " + doc.Styles.Count + " 个样式：\r\n";
    outputText += "========================================\r\n\r\n";

    // 遍历所有样式
    for (let i = 1; i <= doc.Styles.Count; i++) {
        try {
            let style = doc.Styles.Item(i);
            // NameLocal 是本地化名称（如“标题 1”），Name 是内部名称（如“Heading 1”）
            // 建议优先使用 NameLocal
            let name = style.NameLocal;
            let type = "";

            // 判断样式类型，方便筛选
            if (style.Type === 1) type = "[段落] ";
            else if (style.Type === 2) type = "[字符] ";
            else if (style.Type === 3) type = "[表格] ";
            else type = "[其他] ";

            // 拼接字符串
            outputText += type + name + "\r\n";
        } catch (e) {
            // 防止某些系统内置样式无法读取导致报错中断
            outputText += "[读取失败] Index: " + i + "\r\n";
        }
    }

    // --- 关键步骤：创建一个新文档来显示结果 ---
    let newDoc = Application.Documents.Add();
    newDoc.Content.Text = outputText;

    // 可选：提示用户
    alert("样式列表已生成到新文档中！");
}