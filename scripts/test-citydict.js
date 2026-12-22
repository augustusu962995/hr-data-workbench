// 城市词典与站点名/政策城市解析回归用例
// 运行：node scripts/test-citydict.js
'use strict';
const assert = require('assert');
const { isKnownCity, parseCityLabel, stripCityNoise, cityFromFileName, normalizeCity } = require('../core/citydict');
const { pairScore } = require('../core/sitediff');

let pass = 0;
function eq(actual, expected, name) {
  assert.strictEqual(actual, expected, `${name}: 期望 ${JSON.stringify(expected)}，实际 ${JSON.stringify(actual)}`);
  pass++;
  console.log('  PASS', name);
}

// 1) 城市识别与规范化
eq(normalizeCity('北京市'), '北京', '北京 市后缀去掉');
eq(isKnownCity('重庆'), true, '重庆 是城市');
eq(isKnownCity('九江市'), true, '九江市 是城市');
eq(isKnownCity('太原'), true, '太原 是城市');
eq(isKnownCity('驻马店'), true, '驻马店 是城市');
eq(isKnownCity('瓦房店'), true, '瓦房店 是城市');
eq(isKnownCity('大族广场'), false, '大族广场 不是城市');

// 2) 城市级政策声明：只认纯城市，不把多站点表截成城市
eq(parseCityLabel('太原'), '太原', '「太原」→ 太原');
eq(parseCityLabel('太原市'), '太原', '「太原市」→ 太原');
eq(parseCityLabel('太原全部站点'), '太原', '「太原全部站点」→ 太原');
eq(parseCityLabel('太原市全部站点'), '太原', '「太原市全部站点」→ 太原');
eq(parseCityLabel('太原 全部站点'), '太原', '「太原 全部站点」→ 太原');
eq(parseCityLabel('重庆-小象超市'), '', '「重庆-小象超市」不是城市');
eq(parseCityLabel('天津小象超市'), '', '「天津小象超市」不是城市');
eq(parseCityLabel('天津小象超市-南开站'), '', '「天津小象超市-南开站」不是城市');
eq(parseCityLabel('重庆-小象超市 全部站点'), '', '「重庆-小象超市 全部站点」不是城市');
eq(parseCityLabel('北京大悦城'), '', '「北京大悦城」不是城市');
eq(parseCityLabel('北京广场'), '', '「北京广场」不是城市');
eq(parseCityLabel('天通苑'), '天通苑', '「天通苑」词典外 3 字纯中文仍放行（不误伤）');

// 3) 站点名城市噪音：核心 13 城与原逻辑一致；扩展城市按前缀剥离
eq(stripCityNoise('北京大族广场2号仓'), '大族广场2号仓', '北京 前缀剥离');
eq(stripCityNoise('北京市大族广场'), '大族广场', '北京市 前缀剥离');
eq(stripCityNoise('小象超市-北京大族广场'), '小象超市- 大族广场', '分隔符后的核心城市也剥离');
eq(stripCityNoise('北京路'), '北京路', '「北京路」是路名，不剥离');
eq(stripCityNoise('九江贺家山'), '贺家山', '九江 前缀剥离');
eq(stripCityNoise('九江路'), '九江路', '「九江路」是路名，不剥离');
eq(stripCityNoise('九江店'), '九江店', '「九江店」是店名，不剥离');
eq(stripCityNoise('南昌福州路'), '福州路', '南昌前缀剥离但福州路保留（路名保护）');
eq(stripCityNoise('南昌小象超市'), '小象超市', '南昌前缀剥离');

// 4) 文件名城市
eq(cityFromFileName('九江-小象超市薪资体系1.xlsx'), '九江', '九江-… → 九江');
eq(cityFromFileName('北京站点信息表DD24.7.18.xlsx'), '北京', '北京站点信息表… → 北京');
eq(cityFromFileName('九江（小象）.xlsx'), '九江', '全角括号前 → 九江');
eq(cityFromFileName('南昌小象超市薪资体系.xlsx'), '南昌', '南昌小象超市… → 南昌');
eq(cityFromFileName('南昌路招聘明细.xlsx'), '南昌路招聘明细', '「南昌路」是路名，不当城市前缀');

// 5) 站点配对的既有关键场景（不能回归）
//    「九江薪资方案」↔ 云文档第一列「九江」靠 alias 直接认作同一站
eq(pairScore({ name: '九江', alias: '' }, { name: '九江', alias: '九江', area: '' }) >= 0.9, true, '九江薪资方案 ↔ 云文档第一列九江 直接配对');
//    「北京大族广场2号仓」↔「大族广场」
eq(pairScore({ name: '北京大族广场2号仓', alias: '' }, { name: '大族广场', alias: '' }) >= 0.65, true, '北京大族广场2号仓 ↔ 大族广场 配对（单边有仓号按规则降权仍可配）');
//    仓号不同不能配
eq(pairScore({ name: '大族广场1号仓', alias: '' }, { name: '大族广场2号仓', alias: '' }), 0, '仓号不同不配对');
//    新城市前缀：九江万达广场 ↔ 万达广场
eq(pairScore({ name: '九江万达广场', alias: '' }, { name: '万达广场', alias: '' }) >= 0.8, true, '九江万达广场 ↔ 万达广场 配对');
//    云文档「区域:店名」拆开后按 name 配不上：区域 + 店名 组合后要与站点表分散写法配上
{
  const cases = [
    [{ name: '山姆会员商店（河北）', area: '天津' }, { name: '山姆', area: '河北', alias: '山姆' }, '山姆会员商店（河北）↔ 河北：山姆'],
    [{ name: '天津-山姆会员店（红桥仓）', area: '天津' }, { name: '山姆(装备先交)', area: '红桥', alias: '山姆' }, '天津-山姆会员店（红桥仓）↔ 红桥：山姆(装备先交)'],
    [{ name: '天津-山姆会员商店(昆仑)', area: '天津' }, { name: '昆仑山姆（冠兴）', area: '东丽区', alias: '山姆' }, '天津-山姆会员商店(昆仑)↔ 东丽区：昆仑山姆（冠兴）']
  ];
  for (const [site, cloud, label] of cases) {
    const sc = pairScore(site, cloud);
    eq(sc >= 0.9, true, `${label}（分数 ${sc.toFixed(2)}）`);
  }
  // 区域不同的山姆站不能互相配
  eq(pairScore({ name: '山姆会员商店（红桥）', area: '天津' }, { name: '山姆', area: '河北', alias: '山姆' }) < 0.5, true, '红桥山姆 ↛ 河北：山姆');
  eq(pairScore({ name: '山姆会员商店（河北）', area: '天津' }, { name: '山姆(装备先交)', area: '红桥', alias: '山姆' }) < 0.5, true, '河北山姆 ↛ 红桥：山姆');
  eq(pairScore({ name: '天津-山姆会员商店(昆仑)', area: '天津' }, { name: '山姆(装备先交)', area: '红桥', alias: '山姆' }) < 0.5, true, '昆仑山姆 ↛ 红桥：山姆');
}
//    泛称「商圈」不参与模糊配对；连锁门店不能配到不同品牌/无品牌站点
{
  eq(pairScore({ name: '商圈', alias: '' }, { name: '大仟里商圈/肯德基', alias: '肯德基', area: '宝安区' }) === 0, true, '泛称「商圈」↛ 大仟里商圈/肯德基');
  eq(pairScore({ name: '肯德基咸水沽店', alias: '天津永旺梦乐城商圈' }, { name: '咸水沽站', alias: '咸水沽站', area: '津南区' }) === 0, true, '肯德基咸水沽店 ↛ 咸水沽站（连锁品牌不一致）');
  eq(pairScore({ name: '肯德基咸水沽店', alias: '' }, { name: '咸水沽肯德基店', alias: '' }) >= 0.8, true, '肯德基咸水沽店 ↔ 咸水沽肯德基店 可配对');
  eq(pairScore({ name: '天津-山姆会员商店(昆仑)', area: '天津' }, { name: '昆仑山姆（冠兴）', area: '东丽区', alias: '山姆' }) >= 0.9, true, '山姆不受餐饮连锁品牌限制');
}
//    0 号仓就是七鲜：源表写「XX 0号仓」、云文档写「XX七鲜」；「天白堤0号仓」多打一个字也能配上「白堤路七鲜」
{
  eq(pairScore({ name: '七鲜超市天津白堤路0号仓' }, { name: '白堤路七鲜', area: '南开' }) >= 0.9, true, '白堤路0号仓 ↔ 白堤路七鲜');
  eq(pairScore({ name: '大悦汇0号仓' }, { name: '大悦汇七鲜', area: '西青' }) >= 0.9, true, '大悦汇0号仓 ↔ 大悦汇七鲜');
  eq(pairScore({ name: '青旅0号仓' }, { name: '青旅七鲜(0号仓)(冠兴)', area: '河西' }) >= 0.8, true, '青旅0号仓 ↔ 青旅七鲜(0号仓)(冠兴)');
  const typo = pairScore({ name: '七鲜超市天津天白堤0号仓' }, { name: '白堤路七鲜', area: '南开' });
  eq(typo >= 0.5, true, `七鲜超市天津天白堤0号仓 ↔ 白堤路七鲜（容错分 ${typo.toFixed(2)}）`);
  eq(pairScore({ name: '七鲜天津大悦汇0号仓' }, { name: '白堤路七鲜', area: '南开' }) < 0.5, true, '大悦汇0号仓 ↛ 白堤路七鲜（不同仓）');
  eq(pairScore({ name: '七鲜天津大悦汇0号仓' }, { name: '大悦汇1号仓(七鲜)', area: '西青' }) < 0.5, true, '0号仓 ↛ 1号仓（仓号不同不配）');
}
//    省名/大区名不能蹭路名：山姆会员商店（河北） 不能配到 瑞幸咖啡（银河北路发展大厦店）
{
  const fake = pairScore({ name: '山姆会员商店（河北）', alias: '' }, { name: '瑞幸咖啡（银河北路发展大厦店）', alias: '' });
  eq(fake < 0.5, true, `山姆会员商店（河北）↛ 瑞幸咖啡（银河北路…）（实际分数 ${fake.toFixed(2)}）`);
  eq(pairScore({ name: '山姆会员商店（河北）', alias: '' }, { name: '河北：山姆', alias: '' }) >= 0.9, true, '山姆会员商店（河北）↔ 河北：山姆 仍可配对');
  eq(pairScore({ name: '山姆会员商店（河北）', alias: '' }, { name: '河北山姆会员店', alias: '' }) >= 0.5, true, '山姆会员商店（河北）↔ 河北山姆会员店 仍可配对');
}

console.log(`\nALL PASS (${pass} checks)`);
