# ExcelJS 中文文档（精简载体）

> 说明：旧版完整 README_zh.md 已在 #2558 中删除。本文件仅作为精简载体，
> 保留 exceljs/exceljs#2783 对中文文档的修正行（单元格注释 editAs 与图片嵌入示例），
> 避免这些修正随旧文件一并丢失。

## 单元格批注对象位置属性

单元格注释还可以具有属性 'editAs'，该属性将控制注释如何锚定到单元格。
它可以具有以下值之一：

```javascript
ws.getCell('B1').note.editAs = 'twoCell'
```

| Value     | Description |
| --------- | ----------- |
| twoCell | 它指定注释的大小、位置随单元格而变 |
| oneCell | 这是默认值，它指定注释的大小固定，位置随单元格而变 |
| absolute | 它指定注释的大小、位置均固定 |

## 在一定范围内添加图片

使用 `Workbook.addImage` 中的图像 `ID`，可以将图像嵌入工作表中以覆盖一定范围。从该范围计算出的坐标将覆盖从第一个单元格的左上角到第二个单元格的右下角。

```javascript
// 在 B2:D6 上插入图片
worksheet.addImage(imageId2, 'B2:D6');
```

使用结构而不是范围字符串，可以部分覆盖单元格。

请注意，为此使用的坐标系基于零，因此 A1 的左上角将为 `{col：0，row：0}`。单元格的分数可以通过使用浮点数来指定，例如 A1 的中点是 `{col：0.5，row：0.5}`。

```javascript
// 在 B2:D6 的一部分上插入图像
worksheet.addImage(imageId2, {
  tl: new Anchor(worksheet, { col: 1.5, row: 1.5 }),
  br: new Anchor(worksheet, { col: 3.5, row: 5.5 }),
});
```

```javascript
ws.addImage(imageId, {
  tl: new Anchor(worksheet, { col: 0.1125, row: 0.4 }),
  br: new Anchor(worksheet, { col: 2.101046875, row: 3.4 }),
  editAs: 'oneCell'
});
```
