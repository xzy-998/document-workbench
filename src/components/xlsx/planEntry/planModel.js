// 采招计划录入的本地样例配置与行数据：替代采招平台由后端接口提供的
// 部门、业务分类、条线与枚举选项，模板生成、导入解析与审批导出共用。

const yesNoOptions = [{ label: '是', value: '是' }, { label: '否', value: '否' }]

// 枚举选项与采招平台 enumeration 保持一致，值为表单存储值。
export const planListOptions = {
  planTypes: [
    { label: '年度计划', value: '年度计划' },
    { label: '年中增补计划', value: '年中增补计划' },
  ],
  orgForms: [
    { label: '集中采购', value: '集中采购' },
    { label: '框架协议采购', value: '框架协议采购' },
    { label: '分散采购', value: '分散采购' },
    { label: '战略采购', value: '战略采购' },
  ],
  transactionMethods: [
    { label: '公开招标', value: '公开招标' },
    { label: '邀请招标', value: '邀请招标' },
    { label: '比选', value: '比选' },
    { label: '单一来源', value: '单一来源' },
  ],
  coveragePeriods: [
    { label: '一年', value: '一年' },
    { label: '两年', value: '两年' },
    { label: '三年', value: '三年' },
    { label: '四年', value: '四年' },
    { label: '五年', value: '五年' },
    { label: '一事一议', value: '一事一议' },
  ],
  implementations: [
    { label: '目录入围采招', value: '目录入围采招' },
    { label: '二阶段招标-一阶段', value: '二阶段招标-一阶段' },
    { label: '二阶段招标-二阶段', value: '二阶段招标-二阶段' },
    { label: '直接采招', value: '直接采招' },
  ],
  historyRelations: [
    { label: '是', value: '是' },
    { label: '否', value: '否' },
    { label: '25年之前项目', value: '25年之前项目' },
  ],
  yesNoText: yesNoOptions,
  yesNoBoolean: yesNoOptions,
  budgetTables: [
    { label: '2026年度资本性预算', value: '2026年度资本性预算' },
    { label: '2026年度经营预算', value: '2026年度经营预算' },
    { label: '专项维修预算', value: '专项维修预算' },
  ],
  additionReasons: [
    { label: '经营计划调整', value: '经营计划调整' },
    { label: '预算新增', value: '预算新增' },
    { label: '突发业务需求', value: '突发业务需求' },
  ],
  singleSourceReasons: [
    { label: '只能从唯一供应商处采购', value: '只能从唯一供应商处采购' },
    { label: '不可预见的紧急情况，其他方式无法满足时间需求', value: '不可预见的紧急情况，其他方式无法满足时间需求' },
    { label: '保证原项目一致性或服务配套要求', value: '保证原项目一致性或服务配套要求' },
    { label: '招标后仅一家投标或合格投标人', value: '招标后仅一家投标或合格投标人' },
    { label: '其他充分理由需向特定供应商采购', value: '其他充分理由需向特定供应商采购' },
    { label: '申能系统单位关联交易或战略合作采购', value: '申能系统单位关联交易或战略合作采购' },
  ],
}

// 经办部门样例：orgCode 存储值，orgText 展示名，parentName 自动带出的单位名称。
export const planDepartmentOptions = [
  { orgCode: 'CM10', orgName: '采购管理部', orgText: '采购管理部', parentName: '上海燃气有限公司' },
  { orgCode: 'GC20', orgName: '工程管理部', orgText: '工程管理部', parentName: '上海燃气有限公司' },
  { orgCode: 'YY30', orgName: '运营管理部', orgText: '运营管理部', parentName: '上海燃气有限公司' },
  { orgCode: 'CW40', orgName: '财务部', orgText: '财务部', parentName: '上海燃气有限公司' },
  { orgCode: 'XX50', orgName: '信息管理部', orgText: '信息管理部', parentName: '上海燃气有限公司' },
]

// 条线部门样例：对口集团条线部门列的多选项。
export const planLineDepartmentOptions = [
  { label: '生产运营部', value: '生产运营部' },
  { label: '工程建设部', value: '工程建设部' },
  { label: '信息管理部', value: '信息管理部' },
  { label: '安全管理部', value: '安全管理部' },
]

// 业务分类目录：门类 → 大类 → 中类三层树，value 为编码、label 为中文名。
export const planBusinessTypeOptions = [
  {
    label: '货物', value: '01',
    children: [
      {
        label: '燃气设备', value: '0101',
        children: [
          { label: '调压设备', value: '010101' },
          { label: '计量设备', value: '010102' },
        ],
      },
      {
        label: '管材管件', value: '0102',
        children: [
          { label: '钢管', value: '010201' },
          { label: 'PE 管', value: '010202' },
        ],
      },
    ],
  },
  {
    label: '服务', value: '03',
    children: [
      {
        label: '信息技术服务', value: '0301',
        children: [
          { label: '软件开发', value: '030101' },
          { label: '运维服务', value: '030102' },
        ],
      },
      {
        label: '咨询服务', value: '0302',
        children: [
          { label: '造价咨询', value: '030201' },
          { label: '招标代理', value: '030202' },
        ],
      },
    ],
  },
  {
    label: '工程', value: '02',
    children: [
      {
        label: '管道工程', value: '0201',
        children: [
          { label: '市政管道', value: '020101' },
          { label: '庭院管道', value: '020102' },
        ],
      },
    ],
  },
]

// 历史采招结果名称样例：作为关联结果列的下拉选项。
export const planHistoryResultNames = [
  '2025 年度燃气表具框架采购',
  '2025 年度调压器集中采购',
  '营业厅智能终端采购项目',
]

/** 组装模板生成、导入解析与审批导出共用的完整配置。 */
export const buildSamplePlanConfig = () => ({
  lists: planListOptions,
  departments: planDepartmentOptions,
  businessTypes: planBusinessTypeOptions,
  businessCategoryReference: planBusinessTypeOptions,
  lineDepartments: planLineDepartmentOptions,
  historyResultNames: planHistoryResultNames,
})

/** 按编码读取业务分类的中文路径文本，供表格展示。 */
export const getPlanCategoryText = (paths, options = planBusinessTypeOptions) => {
  const list = Array.isArray(paths) ? paths : []
  return list
    .map(path => {
      const codes = Array.isArray(path) ? path : []
      const labels = []
      let current = null
      for (const code of codes) {
        const candidates = current ? current.children : options
        const found = (candidates || []).find(item => String(item?.value) === String(code))
        if (!found) break
        current = found
        labels.push(String(found.label ?? found.value))
      }
      return labels.join(' / ')
    })
    .filter(Boolean)
    .join('、')
}

/** 按编码读取业务类型门类中文名。 */
export const getPlanBusinessTypeLabel = (value, options = planBusinessTypeOptions) =>
  String(options.find(item => String(item?.value) === String(value))?.label ?? value ?? '')

/** 按编码读取条线部门中文名。 */
export const getPlanLineDepartmentText = (codes, options = planLineDepartmentOptions) =>
  (Array.isArray(codes) ? codes : [])
    .map(code => String(options.find(item => String(item.value) === String(code))?.label ?? code))
    .filter(Boolean)
    .join('、')

/** 按编码读取经办部门展示名。 */
export const getPlanDepartmentText = (code, options = planDepartmentOptions) =>
  String(options.find(item => String(item.orgCode) === String(code))?.orgText ?? code ?? '')

/** 创建可直接导出的示例计划行，字段值与导入解析后的存储格式一致。 */
export const createSamplePlanRows = () => ([
  {
    基本信息_计划名称: '2026 年度燃气调压设备框架采购',
    基本信息_经办部门: 'CM10',
    基本信息_单位名称: '上海燃气有限公司',
    基本信息_计划类型: '年度计划',
    基本信息_采购组织形式: '集中采购',
    基本信息_业务类型: '01',
    基本信息_业务大类Code: [['01', '0101']],
    基本信息_业务中类Code: [['01', '0101', '010101']],
    基本信息_采购方式: '公开招标',
    基本信息_投标人主要资格条件: '具备燃气行业调压设备生产许可与近三年同类业绩',
    基本信息_计划内容说明: '为全市管网改造与新建项目集中采购调压设备，含安装指导服务',
    基本信息_计划启动时间: '2026-03-01',
    基本信息_估算含税金额: 4800000,
    基本信息_拟采招覆盖期限: '两年',
    基本信息_实施方式: '目录入围采招',
    采购属性信息_是否有关联同类型历史采招结果: '否',
    采购属性信息_关联同类型历史采招结果Name: '',
    采购属性信息_是否集中采购: '是',
    采购属性信息_是否年度打捆招标: '否',
    采购属性信息_对应预算表名称: '2026年度资本性预算',
    采购属性信息_对口集团条线部门: ['生产运营部', '工程建设部'],
    年中增补计划专用字段_是否已完成事项审核: '',
    年中增补计划专用字段_是否已完成预算申请: '',
    年中增补计划专用字段_新增理由: '',
    单一来源采购专用字段_单一来源理由: '',
    单一来源采购专用字段_单一来源签订公司: '',
    其他信息_是否上级下发采购计划: '否',
    其他信息_备注: '与管网改造年度计划同步实施',
    其他信息_附件: [],
  },
  {
    基本信息_计划名称: '采招平台功能优化迭代开发',
    基本信息_经办部门: 'XX50',
    基本信息_单位名称: '上海燃气有限公司',
    基本信息_计划类型: '年度计划',
    基本信息_采购组织形式: '框架协议采购',
    基本信息_业务类型: '03',
    基本信息_业务大类Code: [['03', '0301']],
    基本信息_业务中类Code: [['03', '0301', '030101']],
    基本信息_采购方式: '邀请招标',
    基本信息_投标人主要资格条件: '具备软件企业认定与能源行业同类系统开发经验',
    基本信息_计划内容说明: '采招平台合同与计划模块功能优化，含一年免费维保',
    基本信息_计划启动时间: '2026-05-01',
    基本信息_估算含税金额: 950000.5,
    基本信息_拟采招覆盖期限: '一年',
    基本信息_实施方式: '直接采招',
    采购属性信息_是否有关联同类型历史采招结果: '是',
    采购属性信息_关联同类型历史采招结果Name: '2025 年度燃气表具框架采购',
    采购属性信息_是否集中采购: '否',
    采购属性信息_是否年度打捆招标: '否',
    采购属性信息_对应预算表名称: '2026年度经营预算',
    采购属性信息_对口集团条线部门: ['信息管理部'],
    年中增补计划专用字段_是否已完成事项审核: '',
    年中增补计划专用字段_是否已完成预算申请: '',
    年中增补计划专用字段_新增理由: '',
    单一来源采购专用字段_单一来源理由: '',
    单一来源采购专用字段_单一来源签订公司: '',
    其他信息_是否上级下发采购计划: '否',
    其他信息_备注: '',
    其他信息_附件: [],
  },
])
