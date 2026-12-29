# MBD 命令

入口：`<技能目录>/.venv/Scripts/python.exe <技能目录>/scripts/swbridge.py mbd <动作>`。

| 动作 | 功能 |
|---|---|
| `status` | 当前配置、DimXpert 标注数量、3D 视图、PDF API 状态 |
| `annotations` | 语义标注名、类型、显示标注和位置、公差显示类型 |
| `entities --kind face/edge/all` | 几何实体、曲面参数、持久引用 |
| `dimension` | 尺寸、位置、基本尺寸或角度的关联 DimXpert 标注 |
| `datum --entity face:N` | 关联基准；标识由 SolidWorks 分配，回读确认 |
| `auto` | 自动尺寸方案，默认拒绝已有标注，避免无意重复 |
| `tolerance` | 为单一且无歧义的显示尺寸设置有符号偏差 |
| `gtol` | 为选定几何创建语义形位公差；要求明确给定数值 |
| `note` | 普通模型注释；不具有语义尺寸含义 |
| `move` | 重新布置已有语义标注 |
| `capture` | 捕获命名 MBD 3D 视图 |
| `publish` | 通过 SolidWorks 原生 API 发布 MBD 3D PDF |
| `copy` | 保存副本并保持源文档身份 |

## 审阅稿示例

以下面、边编号只是语法示例，必须用实际 `entities` 输出重新确定：

```text
mbd status
mbd annotations
mbd entities
mbd copy --out C:/review/part-review.SLDPRT
open C:/review/part-review.SLDPRT
mbd dimension --kind size --entity face:7 --selector cylinder --at=15,5,10 --nominal-only
mbd dimension --kind location --entity face:3 --entity face:5 --at=0,30,10 --nominal-only
mbd note --text "审阅稿 / 公差待确认" --at=-30,40,10
mbd capture --name FRONT_REVIEW --orientation front
```

`dimension --kind location/basic/angle` 需要按顺序选择两个实体；`size` 需要一个实体。`--entity` 可以重复传入，或使用 `ref:BASE64` 持久引用。默认选择器为自动识别，也可明确 `--selector cylinder/plane/hole/...`。

自动尺寸示例：

```text
mbd auto --nominal-only --filter plane --filter cylinder --filter hole --filter counterbore --filter countersink
```

已有标注时只有显式传入 `--allow-existing` 才继续。需要手工指定定位参考时按主、次、第三参考顺序提供三个 `--datum face:N`。自动方案输出仍需回读和工程检查，不保证自动布局达到交付质量。

## 明确给定的公差

```text
mbd tolerance --name "从 annotations 复制的完整名称" --minus=-0.02 --plus=0.03
mbd gtol --entity face:1 --characteristic flatness --tolerance 0.05
```

示例数字不是制造建议。线性偏差使用 mm，角度偏差必须传 `--units degrees`。复合孔显示尺寸、未确认的图样要求不得套用本示例。GD&T 文本录入当前仅支持毫米文档。

## 真正的 3D PDF

```text
mbd publish --out C:/review/part-3d.pdf --theme "C:/installed-theme.pdf" --view FRONT_REVIEW
```

主题路径以本机安装资源为准。可重复传 `--view` 或 `--standard-view front`。原生错误码：1 路径、2 主题、3 未知、4 MBD 授权不可用、5 没有可发布内容。发布失败不自动转成截图 PDF，也不把旧文件存在当作成功。

## 当前验证范围

本机 SW2025 SP2 已验证：读取模型／持久几何引用、保存副本、语义尺寸与位置尺寸插入、单一尺寸偏差设置、捕获 3D 视图、名义尺寸模式。`datum`、`gtol`、基本尺寸和角度尺寸的代码依据官方接口提供，尚待逐类模型测试；不能在未验证返回对象与模型状态前宣称成功。

自动生成的复合沉孔／锥孔标注可能共享显示对象，清除主显示尺寸的公差不一定清除所有子项公差。审阅稿应回查显示文本；如仍出现未确认公差，隐藏该复合显示标注，用明确标为审阅用途的关联几何注释列出名义孔径与深度，保留语义数据供后续审定。不得把普通注释误称为完整语义 PMI。

工程图出图要核对实际显示的尺寸。SW2025 的 `IView.ImportAnnotations` 在本机没有成功导入全部 DimXpert 数据，不可只因调用无异常就当成已标注。可使用工程图视图内 `SelectEntity` 和 `AddHorizontalDimension2` / `AddDiameterDimension2` 创建关联的从动尺寸，再回读每个名义值校验；不要改动模型驱动尺寸。

## 实现与兼容性

基于上游 `matthewsu73/solidworks-bridge` 提交 `994e60c22a2104f8689e8a6cb4ce173404e4c348`，保留 MIT 许可。使用 pywin32 晚绑定；部分 SW2025 DimXpert 选项属性缺少名称查找，采用本机官方类型库公开的 DISPID 回退。

原生 DimXpert 插入接口在 SW2025 SP2 中可能返回 False 但实际创建标注；实现通过前后标注差异确认结果，并保留 `native_result`，不盲目重试。

官方接口参考：

- [InsertSizeDimension](https://help.solidworks.com/2025/English/api/swdimxpertapi/SolidWorks.Interop.swdimxpert~SolidWorks.Interop.swdimxpert.IDimXpertPart~InsertSizeDimension.html)
- [InsertLocationDimension](https://help.solidworks.com/2025/English/api/swdimxpertapi/SolidWorks.Interop.swdimxpert~SolidWorks.Interop.swdimxpert.IDimXpertPart~InsertLocationDimension.html)
- [Capture3DView](https://help.solidworks.com/2025/English/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.IModelDocExtension~Capture3DView.html)

功能声明应以验证结果为准，不把接口存在视作许可证或所有图样类型均已验证。
