// Only true family aliases share installation status. A preview substitute never does.
const families = [
  { names: ['Calibri'], bundled: 'Carlito' },
  { names: ['Calibri Light'], bundled: 'Carlito' },
  { names: ['宋体', 'SimSun'], bundled: '思源宋体' },
  { names: ['新宋体', 'NSimSun'], bundled: '思源宋体' },
  { names: ['黑体', 'SimHei'], bundled: '思源黑体' },
  { names: ['微软雅黑', 'Microsoft YaHei'], bundled: '思源黑体' },
  { names: ['微软雅黑 Light', 'Microsoft YaHei Light'], bundled: '思源黑体' },
  { names: ['微软雅黑 UI', 'Microsoft YaHei UI'], bundled: '思源黑体' },
  { names: ['思源宋体', 'Source Han Serif CN'], bundled: '思源宋体' },
  { names: ['思源黑体', 'Source Han Sans CN'], bundled: '思源黑体' },
  { names: ['Carlito'], bundled: 'Carlito' },
  { names: ['等线', 'DengXian'] },
  { names: ['楷体', 'KaiTi'] },
  { names: ['仿宋', 'FangSong'] },
  { names: ['苹方', 'PingFang SC'] },
];

const byName = new Map(families.flatMap(group =>
  group.names.map(name => [name.toLowerCase(), group] as const),
));

const faces: Record<string, string> = {
  Carlito: 'Zroddoc Carlito',
  思源宋体: 'Zroddoc Source Han Serif',
  思源黑体: 'Zroddoc Source Han Sans',
};

export function bundledPreview(name: string) {
  return byName.get(name.trim().toLowerCase())?.bundled;
}

export function fontAliases(name: string): string[] {
  return byName.get(name.trim().toLowerCase())?.names ?? [name];
}

export function previewFamilies(name: string): string[] {
  const substitute = bundledPreview(name);
  const result = new Set([name, ...fontAliases(name)]);
  if (substitute) result.add(faces[substitute]);
  return [...result];
}
