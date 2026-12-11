# 四阶段论文汇报工作流

四个角色可以由不同 Agent 承担，也可由一个 Agent 顺序执行。共用同一份任务清单，禁止把论文或日志发送给外部服务。优先服从案例的模板、页数、软件、语言、命名及时间限制。下文中 S 为技能绝对路径，其他路径相对于工作目录。正式交付只按案例要求拣选文件，内部索引不要混入正式结果。

## 1  图表提取

使用 Python 3.9+ 和 PyMuPDF。先运行 python "$S/figures.py" paper.pdf figures。检查 index.json 的 unreadable_pages、caption、bbox 和候选图。检测依赖可选取的编号题注，下置题注较可靠，跨页表格、扫描件与多栏分组必须另行检查。按全文图表引用编号和附录逐张清点，不以程序发现数量代替人工核对。

逐图比较坐标、坐标轴、单位、图例、比例尺和边缘文字。按物理页码和 PDF 点记录 regions.json，格式示例为 {"fig-02":{"page":3,"bbox":[60,100,460,350],"checked":true}}。核实之后才设置 checked。漏检项补 caption，误检项填 null。运行 python "$S/figures.py" paper.pdf figures regions.json --only fig-02。原件变更后重跑全部。放大面板时写同名 JSON，存 parent、page、box 和导出 PNG 的 sha256，不得裁去改变结论的上下文。

## 2  证据整理

python "$S/story.py" index paper.pdf candidates.json 仅用于初筛。Agent 读完整论文后编制 evidence.json 数组，每条含 id、claim、page、locator、quote、limit。quote 是同一物理页的连续原文，保留原连字符，页号从 1 开始。claim 应说明条件、方向和结论，limit 区分测量、作者推断、自己推导与不确定性。图像证据选其原文题注作文字锚点并目视核对图。没有文本层时不伪造引文，转用 SKILL.md 的 visual_check 和部分结果路径。表格引用记录行列。按数据划分、指标、单位、基线、重复次数、最佳值或均值进行二次校对。每一个自算数字另记操作数和公式。

## 3  叙事规格

采用金字塔原理。封面给出有条件的中心断言。各章支撑一个分论点，各页先用完整句提出可验证主张，再给证据，最后解释证据与主张的关系。按背景、必要理论、前人及同期研究、核心方法、实验设计、结果与反例、结论组织。不要把标签作为标题。常规组会未规定页数时建议 15–18 页；没有足够证据时应合并。理论论文或综述不要强加实验。

先用 spec.json 保存逐页 title、summary、notes、bridge、visual、page、locator、seconds，再生成实际版式计划 plan.json。用最终计划的秒数和顺序替换草稿，讲稿描述读图路径、比较条件与推论边界，另附带证据定位的备答。改变论点时更新其子页和讲稿，不需要重新裁所有图。

## 4  生成与复核

指定 PPTX 母版、起始稿或具体占位符时使用 deck.py 和 SKILL.md 的模板路径，不用自由版式脚本重画母版。自由版式可使用以下路径。检查 node -p "require.resolve('pptxgenjs')"，本地验证版本为 4.0.1。运行环境缺少 Node 或此库时切回 python-pptx，不假设评测环境安装了全部依赖。

自由版式的 plan.json 顶层含 topic、series、allow_relayout（明确允许时为 true）、font、count、seconds（总预算）、slides。每页都有 sec（如 2.1）、section、title、lead、take、source、ids（证据编号数组）、notes、bridge、seconds、type，按需添加 figures、tables（索引键数组）及 qa。source 须有读者能找到的来源。图路径相对于计划文件。各页类型如下。

- cover 另含 sub。标题可在语义边界手动换行，默认无装饰，只有 coverStyle 为 network 时才绘制网络节点。可用顶层 coverImage、coverRef 和 coverCaption 选用已核验的来源图片、索引编号与图注。
- split 使用 left 和 right 两个面板，w 是左栏英寸宽度，建议 6 至 8。每栏给出 title 和一种内容。image 为 PNG 文件名；bullets 为两至三组 [标签,解释]；表格提供 rows 二维字符串、emphasis 高亮行和可选 widths 比例数组；大数值提供 hero、math、caption；原生柱图提供 chart 对象，含 labels、values（按序列的数字数组组成的数组）、names 和 max。柱图纵轴从零开始，单位和比较口径写进栏标题。面板表格建议不超过五行三列。
- table 直接提供 rows、emphasis 和 widths。适合比较已有方案和控制变量。
- sequence 的 steps 恰好是三组 [动作,符号或短语,解释]。只将有依赖关系的步骤画为顺序。
- summary 的 items 恰好是三组 [类别,核心结论,依据或限制]。

运行顺序如下，按本机路径替换变量。

~~~sh
python "$S/stages.py" paper.pdf figures/index.json evidence.json plan.json
node "$S/compose.cjs" plan.json final
python "$S/stages.py" paper.pdf figures/index.json evidence.json plan.json final
~~~

检查 stage-check.json、map.json、speaker.md、deck.pptx。stages.py 验证证据和文件哈希、页数、引用存在性、讲稿、断言标题的基本形式、字体下限及过渡效果，无法保证语义正确。使用真实的演示软件或可导入 PPTX 的渲染器逐页导出，核对数量，禁止用独立绘制的效果图作为成稿预览。必要时使用 LibreOffice 无界面导出后按物理页渲染 PNG。若检查失败，修复源字段后重建并重新检查。最终回到 SKILL.md 按案例合同写 result.json。

默认蓝白配色，深蓝用于标题和分区，深红仅用于少量关键数据。禁用渐变、动画、转场和入出场效果。全稿选用运行环境已有且覆盖中文的同一字体。标题至少 28 磅，正文和表格 18 磅，来源至少 14 磅。限制单页文字密度，超出时拆分内容、减少列数、将细节移入备注，不能依靠缩小字体通过检查。图片内部字体不可由 PPTX 控制，须补读图说明或放大单个面板。检查所有页的换行、裁切、数字单位和表格列宽。

## 1.4 版按证据选择页面结构

同一页只保留一级导航和一个主张标题。先问读者要判断什么，再选择支持这个判断的版式。避免在标题、导语、表格和结论中重复同一个数字。不同数据集、训练与测试、均值与最佳值必须分开，避免相邻图形暗示不成立的比较。

以下 type 使用 data 对象，其余公共字段沿用前文。图像文件名仍相对计划路径，图片要同时列在 figures 或 tables 中。新增的五种结构分别为：

- formula 用 label、equation、explain、image、caption 使公式与原图互相解释。
- wideFigure 用 image 和 keys（两个面板各一条读图说明）突出需要横向比较的宽图。先核对曲线颜色、线型和数据划分。
- difference 用 caption、rows、widths、emphasis 生成原生对照表，右侧用 focus、value、unit、math 给出差值和可复算依据。留意绝对差与相对降幅。
- ladder 用 steps 输入四组 [条件,指标值,变化描述]。适用于同指标、同协议下的有序方案。箭头表示比较顺序，不表示因果关系。
- contrast 用 columns 输入两组 [指标名,数值,判断,来源或限定]。适用于同一对象在两种评价口径下的表现，不能把训练误差当作泛化成绩。

修改叙事后同步更新讲稿、过渡、数据、证据编号和 spec.json，再执行 stages.py。不要仅通过文字匹配判断语义。核对图中样本是否与标题一致、差值能否从同一口径的数字算出、跨页过渡是否有证据支撑。

## 跨领域候选改进

先判断论文研究类型。观测研究应围绕测量、仪器状态、背景估计、证据强度、模型推断和适用边界组织，避免硬套模型消融。图表检测增加罗马编号和矢量对象聚类，适用于部分双栏 PDF。图表仍须目视核对，尤其是高图裁切、页眉、上置表注和脚注。检查特殊符号、上下标、科学计数法及区间不对称性，文本抽取与原页有冲突时以原页为准。

可在 plan.json 顶层启用 quantitative_check。脚本检查部分常见单位和数字、纯数字表格单元格及区间。自算的加减结果可在对应页的 derivations 数组中填入 x、y、op（add 或 subtract）和 value，两个操作数必须出现在引用原文中。无法可靠提取时标为人工复核，避免为通过检查擅改原文。检测到数字在本页引文中出现，不代表它属于正确的对象或单位。人工逐条确认数值与对象的对应关系、时间先后、单位、正负号、置信区间与可信区间的区别。该检查只用于筛查。

## 根据研究问题选版式

先写听众可能提出的一个具体问题。开场从研究对象的实际处境切入，最后回到同一个问题。假设情境要说明是假设。每页主标题回答一个问题，lead 补比较条件或引导读图，take 解释结果意味着什么。不要把三处改写成同义句。讲稿解释一个读者不容易从页面看出的原因，再让上一页尚未回答的问题引出下一页。前人研究要点明作者、不同做法或结局及留下的缺口。二手综述要说明来源。不得给未读的研究添加细节。

按证据决定信息密度，不按页数复制版式。自由排版可用以下 type，均在 data 内提供数据，页级 tag 可设两至四字的页底提示。标题使用真正换行，禁止把反斜杠和字母 n 直接印出来。禁止用第三方机构标志暗示隶属。
- overview 的 label、paper、meta（四组键值）、route、points（五个具体问题）构成论文信息和汇报主线。
- review 用 label、points（三组短标签和解释）、focus、text、end 展示多条依据与一个关键分歧。
- triptych 的 columns 是三组 [栏目,关键信息,证据,限定]，适合同层比较。不要将不相干的三项硬拼成流程。
- exhibit 在 data.points 中放三组 [短标签,解释]，另一侧用 data.image 与 caption 或 data.rows 与 widths。左宽在页级 w 指定。split 左侧为原图时可开启 enlarge 放大，仍须目视检查图例，用旁边的原生表格复述关键数字。表格仅在明确指定从零开始的 focusColumn 和 emphasis 时突出单个单元格。
- table 可在页级加 intervalPlot 对象，填 min、max、ref、label。仅用于线性轴，rows 为组名、点估计和区间三列，区间以短横线 – 分隔非负端点。明确置信水平、比较组和无效值。不要将比值读成概率差。
- paired 使用 label、focus、pairs（四组 [名称,前值,后值]，前值均小于后值）、min、max、legend、value、explain 展示同尺度比较。标出前后读数的含义，确认各时间点分母是否相同。不要从汇总值推断个体变化。

## 跨来源核验

同时查看摘要、正文、流程图、表注。每个结局单独记录观察单位、纳入与剔除、时间窗、参照组、模型、估计量和不确定性。相同源队列也可能有不同分母。图文不一致时定位原因，无法解释就明确保留分歧，禁止编造统一值。观察性研究区分关联、可能机制和政策外推。综述、理论、工程论文改用其实际对象、前提和评价尺度。

启用 quantitative_check。直接引用的区间应能在引文中找到连续端点。推算区间用 derivations 给出同一中心值的上下误差。不适用时改用独立人工复核，不能为了过检查改原始数字。关键字段由复核者对照原文独立填写页级 bindings 数组，例如 {"id":"E1","path":["rows",1],"span":"原文中包含该行数值的连续片段","expected":["组别","估计值","区间"],"numeric":true}。path 从当前页开始。图内数字用 visualFacts 数组，字段为 asset、locator、path、expected、reviewed，asset 必须列在 figures 或 tables 中。人工核对像素后才填 true。字段锁定防止后续误改，不能证明最初抄录正确。最后逐页反查方向、单位、正负号、前后时间、组名、临床意义和适用范围，尤其检查标题是否扩大了原文结论。
概览可选 data.image，配套 data.sourceCrop 记录 page、bbox、scale、sha256、reviewed。用同版 PyMuPDF 按该区域渲染为无透明 PNG，检查题名未截断且无联系人或无关内容。来源页必须有文字锚点。仅适合可清晰阅读的标题区域，其他情形用可编辑题名。
有足够宽度时给 intervalPlot 增加 insights（两组短标题与解释）、reading、tableTitle。此时切换为区间图、数据表、读图说明三栏。左侧展示无效值，中央保留精确数字，右侧说明方向和不确定性。长组名或多行区间应退回两栏，避免缩字。
