export const workflows = {
 audio: {
  name:'音频与声音设计', description:'配乐、音效、播客与声音交互', emoji:'🎧', color:'mint',
  steps:['声音脚本','分轨与节奏','制作方案与源码'],
  proposal:'按目标时长、听众和播放场景设计声音。给出按秒排列的旁白、音乐或音效片段，以及分轨、音量和淡入淡出安排。',
  review:'核对时间、音量衔接、循环接缝和素材授权。区分实际试听与推测。',
  conclusion:'交付带时间码的声音脚本和分轨表。需要合成时提供可运行的 Web Audio 或 Python 合成源码、试听和导出步骤。列出缺失素材。'
 },
 video: {
  name:'视频与动效', description:'短片、剪辑、字幕与动态图形', emoji:'🎬', color:'peach',
  steps:['脚本分镜','剪辑与动效','字幕及制作文件'],
  proposal:'围绕画幅、时长、帧率和受众设计镜头。逐镜列出起止时间、景别、运动、画面、台词、声音及素材需求。',
  review:'检查镜头连续性、字幕可读性、时间码、总时长和素材缺口。指出未实际观看的部分。',
  conclusion:'交付完整分镜、可保存的 SRT 字幕和剪辑时间表。按需要提供动效源码或渲染脚本、素材路径及导出步骤。'
 },
 interfaceDesign: {
  name:'UI 与交互设计', description:'界面、组件与可交互原型', emoji:'◫', color:'mint',
  steps:['用户路径','视觉与状态','交互原型'],
  proposal:'依据用户参考、屏幕尺寸和现有产品设计主操作路径。明确布局、间距、字号、颜色、组件状态和交互反馈。',
  review:'逐步走查关键操作，检查键盘焦点、对比度、窄窗口、长文本、加载、空白和失败状态。',
  conclusion:'交付可交互原型及设计参数。已有工程沿用其组件和技术栈，新原型可用独立 HTML/CSS/JS。给出逐项验收操作。'
 },
 modeling: {
  name:'3D 建模与场景', description:'模型、材质、灯光与动画', emoji:'◇', color:'lilac',
  steps:['尺寸与结构','材质和布光','建模脚本与导出'],
  proposal:'按用途和参考图拆分几何结构。标明尺寸单位、坐标轴、比例、拓扑、材质、灯光和镜头，区分已知信息与估算。',
  review:'检查尺度、法线、穿插、面数预算、UV、材质路径和目标平台兼容性。',
  conclusion:'按目标软件交付可编辑建模源码。默认 Blender Python，在独立集合创建对象并保留原场景。附运行、检查、保存和 GLB 导出方法。'
 },
 interactive: {
  name:'数字媒体与互动装置', description:'互动叙事、展览与实时视觉', emoji:'✧', color:'peach',
  steps:['体验脚本','输入与反馈','互动作品'],
  proposal:'从观众进入、操作到离开设计体验。列出输入设备、状态变化、视听反馈、场地限制与无设备替代操作。',
  review:'检查触发边界、延迟、性能、长时间运行、无人复位、无障碍和设备离线时的行为。',
  conclusion:'交付可运行的交互原型、素材清单、启动与现场调试步骤。默认用 Canvas 或 WebGL 配合鼠标键盘模拟输入，明确真实硬件待验证项。'
 },
 agentDevelopment: {
  name:'AI 智能体开发', description:'设计并实现面向具体任务的智能体', emoji:'⚙', color:'mint',
  steps:['定义任务和权限', '实现工具与状态', '评测与交付'],
  proposal:'明确使用者、任务边界、输入输出及成功标准。分工实现模型调用、工具参数校验、会话状态及人工审批。沿用现有工程结构，给出可运行的代码或明确的文件改动。',
  review:'检查工具授权、用户取消、失败重试、重复写入、调用预算以及敏感数据处理。用模拟模型核对正常、拒绝和失败路径。',
  conclusion:'交付智能体入口、工具接口、配置示例、启动说明及评测用例。区分实际执行过的检查和待验证项。'
 },
 cloud: {
  name:'网站与云开发',description:'静态网站、云函数和数据库',emoji:'☁',color:'mint',
  steps:['页面与数据模型','云函数与权限','测试和部署'],
  proposal:'按角色实现 CloudBase 项目。前端静态产物置于 dist，入口 index.html。每个 Node.js 云函数独立放在 functions/函数名，提供入口和依赖声明。设计数据库集合、索引、权限和初始化步骤，密钥仅使用云端环境变量。',
  review:'检查前后端参数、身份和数据访问边界、异常反馈、构建产物及回滚方法。明确尚未实测的部分。',
  conclusion:'交付文件、数据库配置步骤、环境变量名称和测试用例。按函数逐个列出发布目录，再列出网站目录。提示用户从工作台部署，只有实际验证后才能报告上线成功。'
 },
 coding: {
  name: '协同编程', description: '按成员专长拆分需求，共同实现并审查代码。', emoji: '💻', color: 'mint',
  steps: ['分工与实现', '交叉审查', '整合代码'],
  proposal: '按自己的角色先给出一个可交付的小模块，列出文件路径、接口和验收条件。若需提供代码，只给最关键的片段，完整实现留到整合阶段。',
  review: '逐项核对不同成员的实现，指出接口冲突、缺失依赖与边界条件，给出具体修正。',
  conclusion: '结合审查意见交付一致的最终版本。每个文件用相对路径作标题，随后是完整代码块。附运行和验证步骤，区分已验证结果与建议检查。'
 },
 brainstorm: {name:'灵感碰撞',description:'一个想法，换几个角度看看。',emoji:'💡',color:'peach',steps:['各自出点子','挑选与质疑','整理好想法'],proposal:'针对这个话题提出有区别的创意与例子，先发散，不急着制定项目计划。',review:'审查这些创意的差异与可行性，保留有价值的反对意见。',conclusion:'输出最值得尝试的创意、保留的分歧，以及一个轻量的下一步。'},
 writing: {name:'一起写点东西',description:'从第一句灵感，到一份像样的成稿。',emoji:'✍️',color:'lilac',steps:['构思与草稿','编辑建议','整合成稿'],proposal:'根据用户的写作要求给出具体草稿或一段可直接使用的文本，不要只讲写作方法。',review:'审查草稿的表达、结构与目标受众，给出具体修改建议。',conclusion:'整合各位成员的草稿和编辑建议，交付一份完整的文字成稿，再简短说明仍需用户确认的地方。'},
 plan: {name:'把想法变成行动',description:'旅行、学习、创作，或者你的下一个项目。',emoji:'🧭',color:'mint',steps:['拆解目标','检查遗漏','形成行动清单'],proposal:'针对用户目标提出具体步骤、所需资源和可验证的结果，不假定这是软件开发项目。',review:'审查计划中的依赖、遗漏与不现实的假设，指出需要用户确认的取舍。',conclusion:'输出有顺序的行动清单、建议负责人、交付物和待确认事项。不要声称已经完成行动。'}
} as const;
export type WorkflowKey=keyof typeof workflows;

export const workflowGroups = {
 '开发':['coding','agentDevelopment','cloud'],
 '设计与媒体':['interfaceDesign','audio','video','modeling','interactive'],
 '写作与策划':['brainstorm','writing','plan'],
} as const satisfies Record<string,readonly WorkflowKey[]>;
