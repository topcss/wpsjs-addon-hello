// 周报格式定制化处理
function weeklyFormat() {
    var doc = window.Application.ActiveDocument;
    var count = doc.Paragraphs.Count;

    // --- 0. 全局初始化：全选并设置 Times New Roman ---
    // 注意：Word/WPS 中西文字体是分开设置的，这里先设西文
    var rangeAll = doc.Range();
    rangeAll.Font.NameFarEast = "方正仿宋_GBK"; // 默认中文字体预设
    rangeAll.Font.Name = "Times New Roman";

    // --- 1. 处理第一行：周报标题 ---
    if (count >= 1) {
        var firstPara = doc.Paragraphs.Item(1).Range;
        firstPara.Font.NameFarEast = "方正小标宋_GBK";
        firstPara.Font.Size = 22; // 二号
        firstPara.ParagraphFormat.Alignment = 1; // 居中
        firstPara.ParagraphFormat.FirstLineIndent = 0; // 取消首行缩进
    }

    // --- 2. 处理第二行：日期 ---
    if (count >= 2) {
        var secondPara = doc.Paragraphs.Item(2).Range;
        secondPara.Font.Size = 14; // 四号
        secondPara.ParagraphFormat.Alignment = 1; // 居中
        secondPara.ParagraphFormat.FirstLineIndent = 0;
    }

    // --- 3. 插入一个空行（在日期后） ---
    if (count >= 2) {
        var needInsert = true;
        // 如果文档原本就有 3 行或以上，检查第 3 行内容
        if (doc.Paragraphs.Count >= 3) {
            var thirdParaText = doc.Paragraphs.Item(3).Range.Text.trim();
            // 如果第 3 行 trim 之后是空的，说明已经是空行了
            if (thirdParaText === "") {
                needInsert = false;
            }
        }

        if (needInsert) {
            var secondParaEnd = doc.Paragraphs.Item(2).Range.End;
            doc.Range(secondParaEnd, secondParaEnd).InsertAfter("\n");
        }

        // 统一设置第 3 行（空行）的格式，确保高度一致
        var emptyPara = doc.Paragraphs.Item(3).Range;
        emptyPara.Font.NameFarEast = "方正仿宋_GBK";
        emptyPara.Font.Size = 10.5; // 五号
        emptyPara.ParagraphFormat.Alignment = 0; // 左对齐
        emptyPara.ParagraphFormat.FirstLineIndent = 0; // 空行通常不缩进
    }

    // --- 4 & 5. 遍历段落处理一级和二级标题 ---
    // 重新计算总行数（因为插入了空行）
    var newCount = doc.Paragraphs.Count;

    for (var i = 4; i <= newCount; i++) {
        var para = doc.Paragraphs.Item(i);
        var text = para.Range.Text.trim();

        // 4. 一级标题判定：以中文数字加顿号开头，如"一、"
        // 正则：^[一二三四五六七八九十]+、
        if (/^[一二三四五六七八九十]+、/.test(text)) {
            para.Range.Font.NameFarEast = "方正黑体_GBK";
            para.Range.Font.Bold = false;
            continue; // 处理完一级跳过后续逻辑
        }

        // 5. 二级标题判定：以括号和中文数字开头，如"（一）"
        // 逻辑：只处理到句号，后续内容保持原样
        if (/^（[一二三四五六七八九十]+）/.test(text)) {
            var fullRange = para.Range;
            var paraText = fullRange.Text;

            // 找到第一个句号的位置
            var periodPos = paraText.indexOf("。");

            if (periodPos !== -1) {
                // 创建一个只包含"（一）...。"的 Range
                var start = fullRange.Start;
                var end = start + periodPos + 1;
                var titlePart = doc.Range(start, end);

                titlePart.Font.NameFarEast = "方正楷体_GBK";
            } else {
                // 如果没找到句号，说明整行都是标题
                fullRange.Font.NameFarEast = "方正楷体_GBK";
            }
        }
    }

    console.log("周报格式处理完成！");
}



export default {
    // 周报格式定制化处理
    weeklyFormat,

}
