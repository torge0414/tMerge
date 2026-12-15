import fs from 'node:fs';
import path from 'node:path';
import * as XLSX from 'xlsx';

const outDir = path.resolve(process.cwd(), 'samples');
fs.mkdirSync(outDir, { recursive: true });

const staffA = [
  ['员工ID', '姓名', '部门', '职级', '月薪(元)', '工作地点', '备注'],
  ['EMP-1001', '林致远', '基础架构部', 'P7', 38000, '上海', '核心系统负责人'],
  ['EMP-1002', '苏晚晴', '产品设计部', 'P6', 29500, '上海', '设计系统专项'],
  ['EMP-1003', '陈墨白', '客户端研发', 'P6', 31000, '北京', '桌面端架构'],
  ['EMP-1004', '周清禾', '数据智能部', 'P7', 41000, '杭州', '算法建模'],
  ['EMP-1005', '沈景川', '商业化研发', 'P5', 24000, '深圳', '季度绩效 A'],
  ['EMP-1007', '陆明轩', '运维安全部', 'P6', 30000, '北京', '已提交内部转岗'],
];

const staffB = [
  ['员工ID', '姓名', '部门', '职级', '月薪(元)', '工作地点', '备注', '2026绩效'],
  ['EMP-1001', '林致远', '基础架构部', 'P8', 45000, '上海', '晋升首席架构师', 'S'],
  ['EMP-1002', '苏晚晴', '产品设计部', 'P6', 29500, '上海', '设计系统专项', 'A'],
  ['EMP-1003', '陈墨白', '客户端研发', 'P7', 35500, '上海', '调任上海研发中心', 'A+'],
  ['EMP-1004', '周清禾', '数据智能部', 'P7', 41000, '杭州', '算法建模', 'A'],
  ['EMP-1005', '沈景川', '商业化研发', 'P6', 28000, '深圳', '年中晋升通过', 'A+'],
  ['EMP-1008', '江屿白', 'AI 平台部', 'P7', 43000, '上海', '12月新入职', '新入职'],
  ['EMP-1009', '顾念安', '产品设计部', 'P6', 30500, '杭州', '交互设计专家', '新入职'],
];

const budgetA = [
  ['部门编码', '部门名称', '负责人', '季度预算(万)', '已使用(万)', '状态'],
  ['DEP-01', '基础架构部', '林致远', 120, 88, '执行中'],
  ['DEP-02', '产品设计部', '苏晚晴', 65, 52, '执行中'],
  ['DEP-03', '客户端研发', '陈墨白', 95, 74, '执行中'],
];

const budgetB = [
  ['部门编码', '部门名称', '负责人', '季度预算(万)', '已使用(万)', '状态'],
  ['DEP-01', '基础架构部', '林致远', 145, 96, '追加审批通过'],
  ['DEP-02', '产品设计部', '苏晚晴', 65, 52, '执行中'],
  ['DEP-03', '客户端研发', '陈墨白', 110, 82, '执行中'],
  ['DEP-04', 'AI 平台部', '江屿白', 180, 35, '新建预算'],
];

const levelRules = [
  ['职级代码', '头衔', '年假天数', '弹性打卡'],
  ['P5', '工程师', 10, '支持'],
  ['P6', '高级工程师', 12, '支持'],
  ['P7', '专家', 15, '支持'],
  ['P8', '首席专家', 15, '支持'],
];

const bonusB = [
  ['项目ID', '项目名称', '负责人', '激励池(万)'],
  ['PRJ-901', '桌面合表引擎升级', '陈墨白', 18],
  ['PRJ-902', '多模型推理加速', '江屿白', 32],
];

const wbA = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wbA, XLSX.utils.aoa_to_sheet(staffA), '员工花名册');
XLSX.utils.book_append_sheet(wbA, XLSX.utils.aoa_to_sheet(budgetA), '部门预算');
XLSX.utils.book_append_sheet(wbA, XLSX.utils.aoa_to_sheet(levelRules), '职级说明');
XLSX.writeFile(wbA, path.join(outDir, '示例_表A.xlsx'));

const wbB = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wbB, XLSX.utils.aoa_to_sheet(staffB), '员工花名册');
XLSX.utils.book_append_sheet(wbB, XLSX.utils.aoa_to_sheet(budgetB), '部门预算');
XLSX.utils.book_append_sheet(wbB, XLSX.utils.aoa_to_sheet(levelRules), '职级说明');
XLSX.utils.book_append_sheet(wbB, XLSX.utils.aoa_to_sheet(bonusB), 'Q4专项激励');
XLSX.writeFile(wbB, path.join(outDir, '示例_表B.xlsx'));

console.log('Generated multi-sheet sample Excel files in:', outDir);
