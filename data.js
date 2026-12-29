// ============================================================
// 布号耗时查询 - 数据文件 (由 update_data.py 自动生成)
// 更新日期: 2026-12-29    布号数: 238    记录数: 1623
//
// 字段说明
//   fabric 布号        shade 色号        color 颜色
//   d060 / d070        D060 / D070 采用耗时(小时)      null=无此工序
//   w060 / w070        采用口径: P80 / 中位数 / 人工
//   n060 / n070        D060 / D070 样本数
//   mtotal             中位数总耗时(小时), 仅供参考
//   total              总耗时(小时) = d060 + d070
//   rounds             预计轮数 = 24 / total - 0.1, 截断到1位小数
//
// 手工修改时: 保持每条记录一行、逗号和引号不要漏; 请改 数据维护.xlsx 后运行
// update_data.py, 不要直接改本文件。
// ============================================================

window.FABRIC_DATA = {
  "updated": "2026-12-29",
  "rows": [
    // ---- 1H00064A (1) ----
    {"fabric": "1H00064A", "shade": "P206701_01", "color": "黑色/ ÐEN", "d060": 6.7, "d070": 10.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 2, "n070": 2},

    // ---- 1H00065A (1) ----
    {"fabric": "1H00065A", "shade": "P206699_01", "color": "麻灰色/DARK GRAY", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},

    // ---- 1H00090A (1) ----
    {"fabric": "1H00090A", "shade": "P206699_01", "color": "麻灰色/DARK GRAY", "d060": 8, "d070": 10.7, "w060": "中位数", "w070": "中位数", "mtotal": 18.7, "total": 18.7, "rounds": 1.1, "n060": 1, "n070": 1},

    // ---- DF03754A (3) ----
    {"fabric": "DF03754A", "shade": "P197980_01", "color": "紅褐色NÂU ĐỎ", "d060": 6, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "DF03754A", "shade": "P198406_01", "color": "淺藍MÀU XANH NHẠT", "d060": 6.9, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "DF03754A", "shade": "P198407_01", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 6.7, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 14.4, "total": 14.4, "rounds": 1.5, "n060": 1, "n070": 2},

    // ---- DF03755A (3) ----
    {"fabric": "DF03755A", "shade": "P192397_01", "color": "深灰/ XÁM ĐẬM", "d060": 9.5, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 18.8, "total": 18.8, "rounds": 1.1, "n060": 5, "n070": 4},
    {"fabric": "DF03755A", "shade": "P192403_01", "color": "木啡/MÀU NÂU NHẠT", "d060": 8, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 1, "n070": 2},
    {"fabric": "DF03755A", "shade": "P197982_01", "color": "灰藍/XÁM XANH", "d060": 7.1, "d070": 6.1, "w060": "中位数", "w070": "中位数", "mtotal": 13.2, "total": 13.2, "rounds": 1.7, "n060": 2, "n070": 3},

    // ---- DI01853A (2) ----
    {"fabric": "DI01853A", "shade": "P130076_21", "color": "MÀU ĐEN", "d060": 15.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.5, "total": 15.6, "rounds": 1.4, "n060": 34, "n070": null},
    {"fabric": "DI01853A", "shade": "P191680_08", "color": "夜寶藍XANH SAPPHIRE ĐÊM", "d060": 16.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 16.2, "total": 16.4, "rounds": 1.3, "n060": 11, "n070": null},

    // ---- DJ03520A (3) ----
    {"fabric": "DJ03520A", "shade": "P192397_02", "color": "深灰 /XÁM ĐẬM", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "DJ03520A", "shade": "P192403_02", "color": "木啡 MÀU NÂU NHẠT", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "DJ03520A", "shade": "P197982_02", "color": "灰藍/ XÁM XANH", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},

    // ---- DJ06524A (1) ----
    {"fabric": "DJ06524A", "shade": "P169224_06", "color": "黑/MÀU ĐEN", "d060": 15.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 1, "n070": null},

    // ---- DJ06627A (2) ----
    {"fabric": "DJ06627A", "shade": "C137521_11", "color": "漂白/TRẮNG", "d060": 11.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 11, "total": 11.8, "rounds": 1.9, "n060": 38, "n070": null},
    {"fabric": "DJ06627A", "shade": "P169224_05", "color": "黑/MÀU ĐEN", "d060": 14.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.8, "total": 14.6, "rounds": 1.5, "n060": 10, "n070": null},

    // ---- DJ07218A (1) ----
    {"fabric": "DJ07218A", "shade": "P183848_06", "color": "MÀU XANH DƯƠNG", "d060": 10.4, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 19.7, "total": 19.7, "rounds": 1.1, "n060": 9, "n070": 7},

    // ---- DJ08709A (8) ----
    {"fabric": "DJ08709A", "shade": "P190372_01", "color": "深寶藍/ MÀU XANH", "d060": 7.3, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 15.7, "total": 15.7, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "DJ08709A", "shade": "P197546_01", "color": "深灰藍/XÁM XANH ĐẬM", "d060": 8.2, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.9, "total": 17.9, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "DJ08709A", "shade": "P197567_01", "color": "淺紫MÀU TÍM NHẠT", "d060": 7.3, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 15, "total": 15, "rounds": 1.5, "n060": 2, "n070": 2},
    {"fabric": "DJ08709A", "shade": "P197807_01", "color": "墨綠/MÀU XANH ĐẬM", "d060": 8.2, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "DJ08709A", "shade": "P197980_01", "color": "紅褐色NÂU ĐỎ", "d060": 6.8, "d070": 7.2, "w060": "中位数", "w070": "中位数", "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "DJ08709A", "shade": "P197981_01", "color": "米杏/ MÀU MƠ", "d060": 6, "d070": 5.4, "w060": "中位数", "w070": "中位数", "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 2, "n070": 2},
    {"fabric": "DJ08709A", "shade": "P198406_01", "color": "淺藍MÀU XANH NHẠT", "d060": 7.6, "d070": 6.2, "w060": "中位数", "w070": "中位数", "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "DJ08709A", "shade": "P198407_01", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 6.4, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": 1},

    // ---- DR05683A (2) ----
    {"fabric": "DR05683A", "shade": "P130076_22", "color": "MÀU ĐEN", "d060": 4.9, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 2, "n070": 1},
    {"fabric": "DR05683A", "shade": "P191680_09", "color": "夜寶藍XANH SAPPHIRE ĐÊM", "d060": 9.7, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 18.7, "total": 18.7, "rounds": 1.1, "n060": 1, "n070": 1},

    // ---- DR05750A (1) ----
    {"fabric": "DR05750A", "shade": "P200262_02", "color": "黑 MAU DEN", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 1, "n070": null},

    // ---- DR05812A (3) ----
    {"fabric": "DR05812A", "shade": "C137521_11", "color": "漂白/TRẮNG", "d060": 17.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 1, "n070": null},
    {"fabric": "DR05812A", "shade": "P169224_05", "color": "黑/MÀU ĐEN", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "DR05812A", "shade": "P169224_06", "color": "黑/MÀU ĐEN", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 5, "n070": null},

    // ---- GHP0041A (1) ----
    {"fabric": "GHP0041A", "shade": "P182013_02", "color": "黑/MÀU ĐEN", "d060": 7.3, "d070": 9.8, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 2, "n070": 1},

    // ---- OD02086A (1) ----
    {"fabric": "OD02086A", "shade": "C137345_17", "color": "白 MAU TRẮNG", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- OD03186A (28) ----
    {"fabric": "OD03186A", "shade": "C01A790_66", "color": "白/TRẮNG", "d060": 10.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.2, "total": 10.5, "rounds": 2.1, "n060": 183, "n070": null},
    {"fabric": "OD03186A", "shade": "P131315_14", "color": "黑/MÀU ĐEN", "d060": 9.4, "d070": 9, "w060": "P80", "w070": "P80", "mtotal": 17.3, "total": 18.4, "rounds": 1.2, "n060": 243, "n070": 227},
    {"fabric": "OD03186A", "shade": "P132467_05", "color": "深玫紅/RED", "d060": 10.3, "d070": 9.8, "w060": "P80", "w070": "P80", "mtotal": 19.5, "total": 20.1, "rounds": 1, "n060": 17, "n070": 18},
    {"fabric": "OD03186A", "shade": "P141994_01", "color": "深灰/MÀU XÁM ĐẬM", "d060": 10.5, "d070": 10.2, "w060": "P80", "w070": "P80", "mtotal": 19.1, "total": 20.7, "rounds": 1, "n060": 12, "n070": 11},
    {"fabric": "OD03186A", "shade": "P141994_18", "color": "深灰XÁM ĐẬM", "d060": 12.5, "d070": 12, "w060": "P80", "w070": "P80", "mtotal": 21.9, "total": 24.5, "rounds": 0.8, "n060": 46, "n070": 38},
    {"fabric": "OD03186A", "shade": "P147022_01", "color": "淺灰", "d060": 7.2, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 16.6, "total": 16.6, "rounds": 1.3, "n060": 2, "n070": 2},
    {"fabric": "OD03186A", "shade": "P147022_16", "color": "淺灰/LIGHT GRAY", "d060": 10.6, "d070": 9.7, "w060": "P80", "w070": "P80", "mtotal": 17.3, "total": 20.3, "rounds": 1, "n060": 78, "n070": 74},
    {"fabric": "OD03186A", "shade": "P152247_11", "color": "暗綠/DARK GREEN", "d060": 10.1, "d070": 11, "w060": "P80", "w070": "P80", "mtotal": 20.1, "total": 21.1, "rounds": 1, "n060": 39, "n070": 37},
    {"fabric": "OD03186A", "shade": "P156577_09", "color": "灰紅/PINK", "d060": 9.8, "d070": 8.2, "w060": "P80", "w070": "中位数", "mtotal": 17.1, "total": 18, "rounds": 1.2, "n060": 11, "n070": 9},
    {"fabric": "OD03186A", "shade": "P184874_04", "color": "深玫紅/RED", "d060": 8.8, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.4, "total": 17.4, "rounds": 1.2, "n060": 2, "n070": 4},
    {"fabric": "OD03186A", "shade": "P184883_01", "color": "灰綠", "d060": 8.7, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": 2},
    {"fabric": "OD03186A", "shade": "P184884_01", "color": "灰藍", "d060": 8.1, "d070": 7, "w060": "中位数", "w070": "中位数", "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 3, "n070": 4},
    {"fabric": "OD03186A", "shade": "P186550_01", "color": "宝蓝/MÀU XANH THAN", "d060": 10.1, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 19.3, "total": 19.3, "rounds": 1.1, "n060": 3, "n070": 3},
    {"fabric": "OD03186A", "shade": "P188711_04", "color": "夜藍ĐÊM XANH", "d060": 10.2, "d070": 9.4, "w060": "P80", "w070": "P80", "mtotal": 18.1, "total": 19.6, "rounds": 1.1, "n060": 57, "n070": 53},
    {"fabric": "OD03186A", "shade": "P188715_01", "color": "酒啡", "d060": 8.7, "d070": 10.1, "w060": "P80", "w070": "P80", "mtotal": 18, "total": 18.8, "rounds": 1.1, "n060": 10, "n070": 10},
    {"fabric": "OD03186A", "shade": "P188912_07", "color": "霧灰/LIGHT PURPLE", "d060": 9, "d070": 9.2, "w060": "P80", "w070": "P80", "mtotal": 16.9, "total": 18.2, "rounds": 1.2, "n060": 20, "n070": 18},
    {"fabric": "OD03186A", "shade": "P188979_02", "color": "深灰藍", "d060": 9.7, "d070": 7.9, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 6, "n070": 5},
    {"fabric": "OD03186A", "shade": "P189220_02", "color": "灰藍MÀU XÁM XANH", "d060": 9.6, "d070": 7.2, "w060": "中位数", "w070": "中位数", "mtotal": 16.8, "total": 16.8, "rounds": 1.3, "n060": 1, "n070": 5},
    {"fabric": "OD03186A", "shade": "P190179_01", "color": "卡其", "d060": 7.4, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 3, "n070": 3},
    {"fabric": "OD03186A", "shade": "P190418_01", "color": "肉色", "d060": 11.9, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 20.3, "total": 20.3, "rounds": 1, "n060": 1, "n070": 1},
    {"fabric": "OD03186A", "shade": "P192134_01", "color": "深欖綠", "d060": 8.7, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 18.4, "total": 18.4, "rounds": 1.2, "n060": 8, "n070": 7},
    {"fabric": "OD03186A", "shade": "P193377_04", "color": "卡其/BROWN", "d060": 9.8, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 19.8, "total": 19.8, "rounds": 1.1, "n060": 5, "n070": 8},
    {"fabric": "OD03186A", "shade": "P193802_01", "color": "青灰/LIGHT GREEN", "d060": 9.5, "d070": 8.9, "w060": "P80", "w070": "P80", "mtotal": 17.6, "total": 18.4, "rounds": 1.2, "n060": 27, "n070": 23},
    {"fabric": "OD03186A", "shade": "P198045_01", "color": "淡綠/LIGHT GREEN", "d060": 8.1, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 16.7, "total": 16.7, "rounds": 1.3, "n060": 3, "n070": 1},
    {"fabric": "OD03186A", "shade": "P198379_01", "color": "茶啡/BROWN", "d060": 8.9, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 18.1, "total": 18.1, "rounds": 1.2, "n060": 3, "n070": 5},
    {"fabric": "OD03186A", "shade": "P198380_01", "color": "灰藍/BLUE", "d060": 9.2, "d070": 6.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.9, "total": 15.9, "rounds": 1.4, "n060": 4, "n070": 3},
    {"fabric": "OD03186A", "shade": "P198381_01", "color": "灰紫/PURPLE", "d060": 9, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 17.8, "total": 17.8, "rounds": 1.2, "n060": 5, "n070": 4},
    {"fabric": "OD03186A", "shade": "P203081_01", "color": "杏黄/YELLOW", "d060": 8.7, "d070": 8, "w060": "中位数", "w070": "P80", "mtotal": 16, "total": 16.7, "rounds": 1.3, "n060": 8, "n070": 10},

    // ---- OD03458A (15) ----
    {"fabric": "OD03458A", "shade": "C01A790_66", "color": "白/TRẮNG", "d060": 8.6, "d070": 3.9, "w060": "中位数", "w070": "中位数", "mtotal": 12.5, "total": 12.5, "rounds": 1.8, "n060": 2, "n070": 2},
    {"fabric": "OD03458A", "shade": "C119289_32", "color": "白 MAU TRANG", "d060": 10.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.4, "total": 10.1, "rounds": 2.2, "n060": 64, "n070": null},
    {"fabric": "OD03458A", "shade": "P131315_14", "color": "黑/MÀU ĐEN", "d060": 8.3, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 18.3, "total": 18.3, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OD03458A", "shade": "P141994_24", "color": "深灰 MÀU XÁM", "d060": 10.7, "d070": 10.8, "w060": "P80", "w070": "P80", "mtotal": 20.5, "total": 21.5, "rounds": 1, "n060": 21, "n070": 22},
    {"fabric": "OD03458A", "shade": "P147022_20", "color": "淺灰 MAU XAM", "d060": 9, "d070": 9.9, "w060": "P80", "w070": "P80", "mtotal": 18, "total": 18.9, "rounds": 1.1, "n060": 23, "n070": 22},
    {"fabric": "OD03458A", "shade": "P156585_04", "color": "深湖綠XANH LỤC HỒ SÂU", "d060": 9.6, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 19, "total": 19, "rounds": 1.1, "n060": 6, "n070": 4},
    {"fabric": "OD03458A", "shade": "P160826_48", "color": "黑 MAU DEN", "d060": 11.6, "d070": 9.2, "w060": "P80", "w070": "P80", "mtotal": 19.4, "total": 20.8, "rounds": 1, "n060": 139, "n070": 122},
    {"fabric": "OD03458A", "shade": "P188711_08", "color": "夜藍XANH ĐÊM", "d060": 10.3, "d070": 9.9, "w060": "P80", "w070": "P80", "mtotal": 18.4, "total": 20.2, "rounds": 1, "n060": 15, "n070": 14},
    {"fabric": "OD03458A", "shade": "P194526_04", "color": "深啡 NÂU SẪM", "d060": 10.8, "d070": 9.9, "w060": "P80", "w070": "P80", "mtotal": 19.7, "total": 20.7, "rounds": 1, "n060": 11, "n070": 13},
    {"fabric": "OD03458A", "shade": "P196376_01", "color": "啡橙NÂU CAM", "d060": 9.8, "d070": 6.7, "w060": "中位数", "w070": "中位数", "mtotal": 16.5, "total": 16.5, "rounds": 1.3, "n060": 7, "n070": 5},
    {"fabric": "OD03458A", "shade": "P204052_01", "color": "灰紫XÁM TÍM", "d060": 8.9, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 4, "n070": 4},
    {"fabric": "OD03458A", "shade": "P204215_01", "color": "淺灰綠XANH XÁM NHẠT", "d060": 8.7, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.4, "total": 17.4, "rounds": 1.2, "n060": 8, "n070": 8},
    {"fabric": "OD03458A", "shade": "P206205_01", "color": "灰藍 XÁM XANH", "d060": 10.3, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.7, "total": 17.7, "rounds": 1.2, "n060": 3, "n070": 2},
    {"fabric": "OD03458A", "shade": "P210072_01", "color": "欖綠XANH Ô LIU", "d060": 9.4, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 19, "total": 19, "rounds": 1.1, "n060": 2, "n070": 2},
    {"fabric": "OD03458A", "shade": "P210073_01", "color": "酒紅MÀU ĐỎ RƯỢU", "d060": 11, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 18.3, "total": 18.3, "rounds": 1.2, "n060": 2, "n070": 2},

    // ---- OD03530A (1) ----
    {"fabric": "OD03530A", "shade": "P181792_03", "color": "黑 MAU DEN", "d060": 6, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 2, "n070": 1},

    // ---- OH00483A (1) ----
    {"fabric": "OH00483A", "shade": "C136904_02", "color": "漂白/TRẮNG", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},

    // ---- OI01040A (4) ----
    {"fabric": "OI01040A", "shade": "C137691_07", "color": "白 MÀU TRẮNG", "d060": 5.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.2, "total": 5.2, "rounds": 4.5, "n060": 1, "n070": null},
    {"fabric": "OI01040A", "shade": "C189340_02", "color": "白色/MÀU TRẮNG", "d060": 5.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 5.4, "total": 5.9, "rounds": 3.9, "n060": 44, "n070": null},
    {"fabric": "OI01040A", "shade": "P142070_03", "color": "黑色/ MÀU ĐEN", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 6, "n070": null},
    {"fabric": "OI01040A", "shade": "P194603_02", "color": "灰紫/ MÀU TÍM NHẠT", "d060": 10.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.1, "total": 10.1, "rounds": 2.2, "n060": 15, "n070": null},

    // ---- OI01811A (1) ----
    {"fabric": "OI01811A", "shade": "C137691_07", "color": "白 MÀU TRẮNG", "d060": 6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6, "total": 6, "rounds": 3.9, "n060": 2, "n070": null},

    // ---- OI01853A (12) ----
    {"fabric": "OI01853A", "shade": "C119562_24", "color": "MÀU TRẮNG", "d060": 5.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.9, "total": 5.9, "rounds": 3.9, "n060": 1, "n070": null},
    {"fabric": "OI01853A", "shade": "C189227_04", "color": "白 MAU TRANG", "d060": 5.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.8, "total": 5.8, "rounds": 4, "n060": 3, "n070": null},
    {"fabric": "OI01853A", "shade": "C189568_01", "color": "表白 /TRẮNG", "d060": 5.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.5, "total": 5.5, "rounds": 4.2, "n060": 1, "n070": null},
    {"fabric": "OI01853A", "shade": "P138793_07", "color": "任意中色 MAU TRUNG BINH BAT KI", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OI01853A", "shade": "P189640_03", "color": "寶藍ĐÁ SAPPHIRE", "d060": 13.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.2, "total": 13.2, "rounds": 1.7, "n060": 3, "n070": null},
    {"fabric": "OI01853A", "shade": "P191680_08", "color": "夜寶藍XANH SAPPHIRE ĐÊM", "d060": 15.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.6, "total": 15.3, "rounds": 1.4, "n060": 14, "n070": null},
    {"fabric": "OI01853A", "shade": "P197330_02", "color": "黑MÀU ĐEN", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 4, "n070": null},
    {"fabric": "OI01853A", "shade": "P205078_02", "color": "灰綠 MÀU XANH XÁM", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "OI01853A", "shade": "P206498_02", "color": "淺灰藍XÁM XANH", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OI01853A", "shade": "P206859_02", "color": "銹色 MÀU GI SÉT", "d060": 14.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "OI01853A", "shade": "P206860_03", "color": "欖綠XANH Ô LIU", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "OI01853A", "shade": "P206863_02", "color": "石杏 MÀU MO", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},

    // ---- OI02930A (3) ----
    {"fabric": "OI02930A", "shade": "C189550_01", "color": "白 MAU TRANG", "d060": 4.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.6, "total": 4.6, "rounds": 5.1, "n060": 5, "n070": null},
    {"fabric": "OI02930A", "shade": "P204261_01", "color": "黑 MAU DEN", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 3, "n070": null},
    {"fabric": "OI02930A", "shade": "P204262_01", "color": "杏卡其MÀU KAKI MƠ", "d060": 12.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.5, "total": 12.5, "rounds": 1.8, "n060": 2, "n070": null},

    // ---- OIM0014A (7) ----
    {"fabric": "OIM0014A", "shade": "P0M9022_15", "color": "黑 MAU DEN", "d060": 7, "d070": 10.5, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 2, "n070": 1},
    {"fabric": "OIM0014A", "shade": "P200055_01", "color": "灰粉紅XÁM HỒNG", "d060": 6.3, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OIM0014A", "shade": "P200202_01", "color": "鮮橙CAM TƯƠI", "d060": 6, "d070": 9.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OIM0014A", "shade": "P200203_01", "color": "暗紫MÀU TÍM ĐẬM", "d060": 4.9, "d070": 10.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OIM0014A", "shade": "P200204_01", "color": "草綠CỎ XANH", "d060": 5.3, "d070": 8.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OIM0014A", "shade": "P200205_01", "color": "深灰XÁM ĐẬM", "d060": 5.5, "d070": 11.5, "w060": "中位数", "w070": "中位数", "mtotal": 17, "total": 17, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OIM0014A", "shade": "P201896_02", "color": "浅灰兰 - XÁM XANH NHẠT", "d060": 8.1, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 16.4, "total": 16.4, "rounds": 1.3, "n060": 1, "n070": 1},

    // ---- OJ00004A (1) ----
    {"fabric": "OJ00004A", "shade": "C01A844_32", "color": "白 MAU TRANG", "d060": 4.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.3, "total": 4.3, "rounds": 5.4, "n060": 1, "n070": null},

    // ---- OJ00007A (31) ----
    {"fabric": "OJ00007A", "shade": "P00P500_05", "color": "淺粉紅", "d060": 6.5, "d070": 5.8, "w060": "中位数", "w070": "中位数", "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 8, "n070": 8},
    {"fabric": "OJ00007A", "shade": "P00U636_01", "color": "杏肉色MÀU THỊT MƠ", "d060": 6.1, "d070": 8.9, "w060": "中位数", "w070": "中位数", "mtotal": 15, "total": 15, "rounds": 1.5, "n060": 4, "n070": 4},
    {"fabric": "OJ00007A", "shade": "P00V065_51", "color": "黑/MÀU ĐEN", "d060": 5.6, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 13.3, "total": 13.3, "rounds": 1.7, "n060": 7, "n070": 7},
    {"fabric": "OJ00007A", "shade": "P02A254_12", "color": "肉杏QUẢ MƠ", "d060": 6.3, "d070": 7.9, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 6, "n070": 4},
    {"fabric": "OJ00007A", "shade": "P04D657_11", "color": "紫藍 MÀU XANH TÍM", "d060": 6.4, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P0Z5773_03", "color": "淺桃肉THỊT ĐÀO NHẠT", "d060": 6.7, "d070": 6.4, "w060": "中位数", "w070": "中位数", "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 6, "n070": 6},
    {"fabric": "OJ00007A", "shade": "P0Z5868_01", "color": "肉色", "d060": 6.2, "d070": 7.9, "w060": "中位数", "w070": "中位数", "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 6, "n070": 5},
    {"fabric": "OJ00007A", "shade": "P123213_10", "color": "淺桃肉 MÀU THỊT ĐÀO", "d060": 8.1, "d070": 6.8, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P128758_20", "color": "淺桃肉THỊT QUẢ ĐÀO NHẠT", "d060": 7.1, "d070": 7, "w060": "中位数", "w070": "中位数", "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 5, "n070": 4},
    {"fabric": "OJ00007A", "shade": "P129524_10", "color": "淺灰 MÀU XÁM NHẠT", "d060": 7.7, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.5, "total": 15.5, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P135880_10", "color": "淺紫藍 MÀU TÍM NHẠT", "d060": 7.3, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 2, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P142477_01", "color": "肉色", "d060": 6.8, "d070": 8, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 8, "n070": 6},
    {"fabric": "OJ00007A", "shade": "P153499_02", "color": "淺灰藍/ MÀU XÁM", "d060": 6.8, "d070": 6.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.3, "total": 13.3, "rounds": 1.7, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P158018_08", "color": "灰河藍 XAM XANH", "d060": 6.3, "d070": 6.1, "w060": "中位数", "w070": "中位数", "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P158562_14", "color": "深藍XANH ĐẬM", "d060": 7.6, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P161170_04", "color": "霧灰 MAU XAM", "d060": 6.7, "d070": 7.9, "w060": "中位数", "w070": "中位数", "mtotal": 14.6, "total": 14.6, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P161682_02", "color": "卡其KǍQÍ", "d060": 6.3, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 9, "n070": 8},
    {"fabric": "OJ00007A", "shade": "P165142_09", "color": "淺桃肉 MAU THIT DAO", "d060": 6.4, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P165628_16", "color": "乳白 MAU TRANG", "d060": 6.2, "d070": 5.8, "w060": "中位数", "w070": "中位数", "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 2, "n070": 2},
    {"fabric": "OJ00007A", "shade": "P166030_14", "color": "淡粉紅 MÀU HỒNG NHẠT", "d060": 6.2, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P166625_05", "color": "肉色 MAU MƠ", "d060": 6.3, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 3, "n070": 2},
    {"fabric": "OJ00007A", "shade": "P167253_01", "color": "褐色MÀU NÂU", "d060": 6.5, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 4, "n070": 3},
    {"fabric": "OJ00007A", "shade": "P167407_10", "color": "米白/ MÀU TRẮNG NGÀ", "d060": 8.4, "d070": 5.6, "w060": "中位数", "w070": "中位数", "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P170164_07", "color": "石杏 MÀU MƠ", "d060": 5.5, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 13.3, "total": 13.3, "rounds": 1.7, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P174435_06", "color": "灰綠 MAU XANH", "d060": 7, "d070": 8.9, "w060": "中位数", "w070": "中位数", "mtotal": 15.9, "total": 15.9, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P175708_04", "color": "褐灰MÀU NÂU XÁM", "d060": 7.8, "d070": 8.9, "w060": "中位数", "w070": "中位数", "mtotal": 16.7, "total": 16.7, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P177463_04", "color": "深紅 ĐỎ ĐẬM", "d060": 7.5, "d070": 6.9, "w060": "中位数", "w070": "中位数", "mtotal": 14.4, "total": 14.4, "rounds": 1.5, "n060": 2, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P178642_05", "color": "桃肉MÀU THỊT QUẢ ĐÀO", "d060": 6.9, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P179918_04", "color": "淺紫藍TÍM NHẠT-XANH LAM", "d060": 7.6, "d070": 5.8, "w060": "中位数", "w070": "中位数", "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P198715_02", "color": "深灰棕NÂU XÁM ĐẬM", "d060": 9.5, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 18.7, "total": 18.7, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OJ00007A", "shade": "P206220_03", "color": "淺灰藍 XÁM XANH NHẠT", "d060": 7.9, "d070": 6, "w060": "中位数", "w070": "中位数", "mtotal": 13.9, "total": 13.9, "rounds": 1.6, "n060": 1, "n070": 1},

    // ---- OJ00008A (2) ----
    {"fabric": "OJ00008A", "shade": "P114412_07", "color": "肉杏THỊT MƠ", "d060": 6.7, "d070": 7.5, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OJ00008A", "shade": "P147436_75", "color": "黑ĐEN", "d060": 5.1, "d070": 6.6, "w060": "中位数", "w070": "中位数", "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": 1},

    // ---- OJ00015A (22) ----
    {"fabric": "OJ00015A", "shade": "C119486_06", "color": "白 MAU TRANG", "d060": 6.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.2, "total": 6.2, "rounds": 3.7, "n060": 5, "n070": null},
    {"fabric": "OJ00015A", "shade": "C137345_59", "color": "白 TRẮNG", "d060": 15.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P100071_70", "color": "卡其KAKI", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "OJ00015A", "shade": "P103047_38", "color": "桃肉THỊT ĐÀO", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P103135_40", "color": "灰紫MÀU TÍM XÁM", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P105254_24", "color": "淺灰MÀU XÁM NHẠT", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P107693_60", "color": "淺褐NÂU NHẠT", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "OJ00015A", "shade": "P107756_24", "color": "米杏 MÀU MƠ", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P120121_13", "color": "深紫MÀU TÍM ĐẬM", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P121148_95", "color": "卡其 MÀU KAKI", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 4, "n070": null},
    {"fabric": "OJ00015A", "shade": "P132099_09", "color": "薄荷藍MÀU XANH BẠC HÀ", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P147436_94", "color": "黑ĐEN", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 5, "n070": null},
    {"fabric": "OJ00015A", "shade": "P149002_07", "color": "肉色 MÀU MO", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P153162_22", "color": "酒紫TÍM RƯỢU VANG", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P159630_33", "color": "酒紫紅ĐỎ TÍM MÀU RƯỢU VANG", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P179384_04", "color": "淡紫紅 HỒNG TÍM NHẠT", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P179450_11", "color": "淺灰藍XÁM XANH NHẠT", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P190165_05", "color": "灰河藍 XÁM XANH", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P198317_03", "color": "暗雀藍XANH ĐẬM", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P198318_03", "color": "淺灰 MAU XAM", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 3, "n070": null},
    {"fabric": "OJ00015A", "shade": "P199924_02", "color": "暗河藍XANH SÔNG ĐẬM", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00015A", "shade": "P202731_02", "color": "淡藍MÀU XANH NHẠT", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},

    // ---- OJ00071A (119) ----
    {"fabric": "OJ00071A", "shade": "C189253_01", "color": "白TRẮNG", "d060": 3.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 3.1, "total": 3.1, "rounds": 7.6, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P00V065_42", "color": "黑/MÀU ĐEN", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 8, "n070": null},
    {"fabric": "OJ00071A", "shade": "P00V065_47", "color": "黑/MÀU ĐEN", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P03V046_12", "color": "肉色 MÀU MƠ", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P04D657_12", "color": "紫藍 MÀU XANH TÍM", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P0Z7135_03", "color": "肉色", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P101817_19", "color": "淡灰藍XÁM NHẠT XANH LAM", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P102534_18", "color": "褐灰紅NÂU ĐỎ", "d060": 1.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 1.2, "total": 1.2, "rounds": 19.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P102538_06", "color": "桃肉紅MÀU ĐỎ ĐÀO", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P103964_20", "color": "灰杏 灰杏MƠ XÁM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P106566_26", "color": "淺膚色MÀU DA SÁNG", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P112441_13", "color": "淺灰綠 MÀU XANH", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P113997_03", "color": "淺卡其MÀU KAKI NHẠT", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P114625_08", "color": "淺粉紅 MAU HONG", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P123424_03", "color": "桃肉THỊT QUẢ ĐÀO", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P125825_03", "color": "淺桃肉 THỊT QUẢ ĐÀO NHẠT", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P126025_10", "color": "杏黃 MÀU MƠ", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P126415_06", "color": "粉紅 MAU HONG", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P127761_06", "color": "米白TRẮNG ĐỤC", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P128165_01", "color": "霧粉紅HỒNG LÌ", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 4, "n070": null},
    {"fabric": "OJ00071A", "shade": "P129251_06", "color": "欖綠MÀU XANH Ô LIU", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P129524_11", "color": "淺灰 MÀU XÁM NHẠT", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P135880_11", "color": "淺紫藍 MÀU TÍM", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P139783_03", "color": "淺紫藍TÍM XANH NHẠT", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P141401_06", "color": "粉紅 MAU HONG", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P141401_07", "color": "粉紅HỒNG", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P146401_03", "color": "淺褐NÂU NHẠT", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P150338_05", "color": "淡綠 MÀU XANH", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P154097_04", "color": "深欖綠MÀU XANH Ô LIU ĐẬM", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P158032_05", "color": "豆芽綠 XANH LÁ MẦM", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P158191_05", "color": "米白 TRANG", "d060": 5.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.6, "total": 5.6, "rounds": 4.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P158783_13", "color": "灰褐紅ĐỎ NÂU XÁM", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P160031_06", "color": "淺灰紅XÁM NHẠT-ĐỎ", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P160182_06", "color": "灰褐紅 MÀU ĐỎ XÁM NÂU", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P160183_03", "color": "粉紅 MÀU HÔNG", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P160848_06", "color": "枯綠 MAU XANH", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P160864_05", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P161170_07", "color": "霧灰 MÀU XÁM TRO", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P161821_05", "color": "橙紅MÀU CAM ĐỎ", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P161822_02", "color": "翠湖綠XANH NGỌC", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P163451_02", "color": "淺紫 TÍM NHẠT", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P163453_06", "color": "天藍MÀU XANH DA TRỜI", "d060": 6.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.7, "total": 6.7, "rounds": 3.4, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P164676_05", "color": "暗藍 XANH DAM", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P165000_06", "color": "淺灰 XÁM NHẠT", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P165142_07", "color": "淺桃肉THỊT QUẢ ĐÀO NHẠT", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P165361_08", "color": "淺灰紅 MAU HONG", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P165628_07", "color": "乳白 MÀU TRẮNG", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 4, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166030_07", "color": "淡粉紅MÀU HỒNG NHẠT", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166164_04", "color": "灰紫 TÍM XÁM", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166266_01", "color": "酒紫紅ĐỎ TÍM RƯỢU VANG.", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166553_04", "color": "銀灰MÀU XÁM BẠC", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166562_03", "color": "米黃BE", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166563_10", "color": "淡紫TÍM NHẠT", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P166624_08", "color": "褐灰NÂU XÁM", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P167246_03", "color": "肉色 MÀU DA", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 4, "n070": null},
    {"fabric": "OJ00071A", "shade": "P167248_07", "color": "淺黃VÀNG NHẠT", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P167410_05", "color": "淡灰綠XANH XÁM NHẠT", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168027_03", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 6.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.8, "total": 6.8, "rounds": 3.4, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168077_02", "color": "淺藍 XANH NHẠT", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168115_05", "color": "褐啡 NÂU CÀ PHÊ", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168228_07", "color": "淡黃MÀU VÀNG NHẠT", "d060": 6.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.7, "total": 6.7, "rounds": 3.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168336_08", "color": "淡灰MÀU XÁM NHẠT", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168340_04", "color": "灰色 MAU MA CROM", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P168341_03", "color": "水藍 MAU XANH NUOC BIEN", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P169141_12", "color": "霧粉紅HỒNG LÌ", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P169245_07", "color": "杏卡其MÀU KHAKI MƠ", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P170164_06", "color": "石杏MÀU ĐÁ PHA CAM MƠ", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P170726_02", "color": "杏肉色MÀU THỊT QUẢ MƠ", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P170898_04", "color": "暗水藍NƯỚC XANH THẪM", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P171324_02", "color": "深湖綠HỒ XANH SÂU", "d060": 14.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.6, "total": 14.6, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P173732_03", "color": "淡藍 MÀU XANH NHẠT", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P173769_07", "color": "灰藍XÁM XANH", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P173959_05", "color": "蝦紅MÀU ĐỎ", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P174006_07", "color": "淺桃肉THỊT ĐÀO NHẠT", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P174434_02", "color": "粉紫紅HỒNG TÍM ĐỎ", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P174953_02", "color": "奶白 MAU TRANG", "d060": 4.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.6, "total": 4.6, "rounds": 5.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P174953_07", "color": "奶白 MAU TRANG", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 4, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175101_04", "color": "淺紫 淺紫MÀU TÍM NHẠT", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175102_01", "color": "灰紫紅 XÁM-TÍM-ĐỎ", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175102_07", "color": "灰紫紅TÍM XÁM", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175254_02", "color": "淡粉紅 MAU HONG", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175592_03", "color": "褐紅NÂU ĐỎ", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175690_04", "color": "暗玫紅ĐỎ HỒNG ĐẬM", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175705_02", "color": "肉色MÀU DA", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P175708_05", "color": "褐灰MÀU NÂU XÁM", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P176022_03", "color": "肉色 MAU MƠ", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P176611_03", "color": "深紅MÀU ĐỎ SẪM", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P176719_04", "color": "淤紅 MÀU ĐỎ", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P177083_06", "color": "淺紫灰MÀU TÍM XÁM NHẠT", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P177364_07", "color": "奶白 MÀU TRẮNG SỮA", "d060": 6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6, "total": 6, "rounds": 3.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P177683_04", "color": "淡紫紅 MAU HONG TIM NHAT", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P177741_03", "color": "淺灰藍XÁM NHẠT XANH LAM", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P178011_04", "color": "淺灰紅XÁM NHẠT-ĐỎ", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 3, "n070": null},
    {"fabric": "OJ00071A", "shade": "P178422_05", "color": "豆芽黃GIÁ ĐỖ VÀNG", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P178727_03", "color": "粉藕色MÀU ĐỎ PHẤN", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P178960_01", "color": "灰粉紅 MAU HONG", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P179049_03", "color": "淺紫紅ĐỎ TÍM NHẠT", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P179674_02", "color": "煙灰XÁM KHÓI", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P179918_01", "color": "淺紫藍MÀU TÍM XANH NHẠT", "d060": 6.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.9, "total": 6.9, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P182111_05", "color": "黑 ĐEN", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P184424_02", "color": "深紅ĐỎ ĐẬM", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P190338_01", "color": "煙灰藍 XANH TRO KHÓI", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P190684_02", "color": "米杏 MAU MO", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P190686_01", "color": "深灰XÁM ĐẬM", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P191629_02", "color": "雀藍 XANH DA TRỜI", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P200526_02", "color": "棗紅TÁO TÀU ĐỎ", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P201060_02", "color": "灰蓝 MAU XANH NHAT", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P201781_01", "color": "淺藍XANH NHẠT", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P204428_01", "color": "暗紅ĐỎ ĐẬM", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P205901_01", "color": "淺灰紫 TÍM XÁM NHẠT", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P205902_01", "color": "淺桃肉THỊT ĐÀO NHẸ", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P205905_01", "color": "桃粉紅MÀU HỒNG ĐÀO", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P205906_01", "color": "玫粉紅 HỒNG PHẤN", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "OJ00071A", "shade": "P205937_01", "color": "桃肉 MÀU THỊT ĐÀO", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P206203_01", "color": "卡其 VẢI MÀU KAKI", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P206220_01", "color": "淺灰藍XANH XÁM NHẠT", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P207055_01", "color": "淡灰MÀU XÁM NHẠT", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P209127_01", "color": "卡其MÀU KAKI", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00071A", "shade": "P209969_01", "color": "淡灰藍/MÀU XÁM XANH NHẠT", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 1, "n070": null},

    // ---- OJ00101A (11) ----
    {"fabric": "OJ00101A", "shade": "P178745_04", "color": "深灰色 MÀU XÁM NHẠT", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P197649_11", "color": "梅紅 MÀU ĐỎ", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P200016_03", "color": "芥綠 MÀU XANH", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P200592_05", "color": "淺粉紅 MÀU HỒNG", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P201476_04", "color": "米白 MÀU TRẮNG", "d060": 6.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.8, "total": 6.8, "rounds": 3.4, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P202664_04", "color": "黑 MÀU ĐEN", "d060": 6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6, "total": 6, "rounds": 3.9, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P204275_03", "color": "寶藍 MÀU XANH NAVY", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P204442_02", "color": "酒紫 MÀU RƯỢU", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P204445_03", "color": "灰欖綠 MAU XANH", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P206551_02", "color": "大红-MÀU ĐỎ", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00101A", "shade": "P206588_01", "color": "寶藍-MÀU XANH THAN", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},

    // ---- OJ00126A (5) ----
    {"fabric": "OJ00126A", "shade": "C137588_01", "color": "白/TRẮNG", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ00126A", "shade": "C137589_04", "color": "白/TRẮNG", "d060": 5.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.9, "total": 5.9, "rounds": 3.9, "n060": 9, "n070": null},
    {"fabric": "OJ00126A", "shade": "P177125_03", "color": "黑/MÀU ĐEN", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 7, "n070": null},
    {"fabric": "OJ00126A", "shade": "P177130_03", "color": "桃肉THỊT ĐÀO", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 4, "n070": null},
    {"fabric": "OJ00126A", "shade": "P205985_06", "color": "深紫 MÀU TÍM ĐẬM", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 1, "n070": null},

    // ---- OJ00445A (2) ----
    {"fabric": "OJ00445A", "shade": "C108088_36", "color": "白 MAU TRANG", "d060": 7.2, "d070": 3.5, "w060": "中位数", "w070": "中位数", "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": 1},
    {"fabric": "OJ00445A", "shade": "P100075_33", "color": "黑 MAU DEN", "d060": 5.4, "d070": 7.2, "w060": "中位数", "w070": "中位数", "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 1, "n070": 1},

    // ---- OJ03277A (2) ----
    {"fabric": "OJ03277A", "shade": "C111822_20", "color": "白 TRẮNG", "d060": 6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6, "total": 6, "rounds": 3.9, "n060": 1, "n070": null},
    {"fabric": "OJ03277A", "shade": "P182395_04", "color": "黑 MAU DEN", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},

    // ---- OJ05662A (1) ----
    {"fabric": "OJ05662A", "shade": "P190135_02", "color": "黑 MÀU ĐEN", "d060": 6.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.7, "total": 6.7, "rounds": 3.4, "n060": 2, "n070": null},

    // ---- OJ06827A (19) ----
    {"fabric": "OJ06827A", "shade": "C136689_05", "color": "白/TRẮNG", "d060": 9.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.7, "total": 9.8, "rounds": 2.3, "n060": 10, "n070": null},
    {"fabric": "OJ06827A", "shade": "P131315_22", "color": "黑色/ MÀU ĐEN", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 8, "n070": null},
    {"fabric": "OJ06827A", "shade": "P132467_04", "color": "深玫紅/RED", "d060": 14.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 2, "n070": null},
    {"fabric": "OJ06827A", "shade": "P141994_22", "color": "深灰XÁM ĐẬM", "d060": 14.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 3, "n070": null},
    {"fabric": "OJ06827A", "shade": "P147022_19", "color": "淺灰/LIGHT GRAY", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 6, "n070": null},
    {"fabric": "OJ06827A", "shade": "P152247_13", "color": "暗綠/DARK GREEN", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 4, "n070": null},
    {"fabric": "OJ06827A", "shade": "P156577_08", "color": "灰紅/PINK", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "OJ06827A", "shade": "P184874_06", "color": "深玫紅/RED", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "OJ06827A", "shade": "P188711_06", "color": "夜藍ĐÊM XANH", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 8, "n070": null},
    {"fabric": "OJ06827A", "shade": "P188912_09", "color": "霧灰/LIGHT PURPLE", "d060": 14.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 3, "n070": null},
    {"fabric": "OJ06827A", "shade": "P189220_04", "color": "灰藍MÀU XÁM XANH", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "OJ06827A", "shade": "P193377_08", "color": "卡其/BROWN", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 3, "n070": null},
    {"fabric": "OJ06827A", "shade": "P193802_03", "color": "青灰/LIGHT GREEN", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "OJ06827A", "shade": "P198045_03", "color": "淡綠/CREAM", "d060": 6.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.5, "total": 6.5, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "OJ06827A", "shade": "P198045_03", "color": "淡綠/LIGHT GREEN", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OJ06827A", "shade": "P198379_03", "color": "茶啡/BROWN", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "OJ06827A", "shade": "P198380_03", "color": "灰藍/BLUE", "d060": 13.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.9, "total": 13.9, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "OJ06827A", "shade": "P198381_03", "color": "灰紫/ PURPLE", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 2, "n070": null},
    {"fabric": "OJ06827A", "shade": "P203081_03", "color": "杏黄/YELLOW", "d060": 5.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.6, "total": 5.6, "rounds": 4.1, "n060": 1, "n070": null},

    // ---- OJ07053A (1) ----
    {"fabric": "OJ07053A", "shade": "P147436_38", "color": "黑/MÀU ĐEN", "d060": 4.3, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": 1},

    // ---- OJ07218A (7) ----
    {"fabric": "OJ07218A", "shade": "C189340_01", "color": "漂白TẨY TRẮNG", "d060": 9.2, "d070": 6, "w060": "中位数", "w070": "中位数", "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 4, "n070": 1},
    {"fabric": "OJ07218A", "shade": "P192558_01", "color": "大红ĐỎ TƯƠI", "d060": 8.5, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 18.2, "total": 18.2, "rounds": 1.2, "n060": 3, "n070": 2},
    {"fabric": "OJ07218A", "shade": "P192707_01", "color": "粉紅HỒNG", "d060": 7.5, "d070": 7.2, "w060": "中位数", "w070": "中位数", "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 5, "n070": 2},
    {"fabric": "OJ07218A", "shade": "P193451_01", "color": "浅卡其KAKI NHẠT", "d060": 7.8, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 16.1, "total": 16.1, "rounds": 1.3, "n060": 4, "n070": 4},
    {"fabric": "OJ07218A", "shade": "P194602_01", "color": "黄色VÀNG", "d060": 5.5, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 2, "n070": 1},
    {"fabric": "OJ07218A", "shade": "P194603_01", "color": "浅紫TÍM NHẠT", "d060": 7.8, "d070": 8, "w060": "中位数", "w070": "中位数", "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OJ07218A", "shade": "P194670_01", "color": "浅兰XANH NHẠT", "d060": 7.9, "d070": 6.1, "w060": "中位数", "w070": "中位数", "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 3, "n070": 2},

    // ---- OJ07382A (29) ----
    {"fabric": "OJ07382A", "shade": "C137345_58", "color": "白/ MAU TRANG", "d060": 5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5, "total": 5, "rounds": 4.7, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "C137345_72", "color": "白 MÀU TRANG", "d060": 2.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 2.7, "total": 2.7, "rounds": 8.7, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P100071_69", "color": "卡其 MÀU KAKI", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 3, "n070": null},
    {"fabric": "OJ07382A", "shade": "P100071_81", "color": "卡其MÀU KAKI", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 6, "n070": null},
    {"fabric": "OJ07382A", "shade": "P100075_96", "color": "黑 MÀU ĐEN", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 6, "n070": null},
    {"fabric": "OJ07382A", "shade": "P104248_30", "color": "淺卡其 KAKI NHẠT", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 3, "n070": null},
    {"fabric": "OJ07382A", "shade": "P104629_51", "color": "米白 MÀU TR?NG", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P105314_81", "color": "灰桃肉 MÀU DA ĐÀO", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P107693_57", "color": "淺褐 NÂU NHAT", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P107693_70", "color": "淺褐 NÂU NHẠT", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P113893_03", "color": "杏卡其 MÀU KAKI", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P114412_24", "color": "肉杏MÀU DA", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 4, "n070": null},
    {"fabric": "OJ07382A", "shade": "P123530_18", "color": "粉紅 HỒNG", "d060": 6.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.9, "total": 6.9, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P147436_92", "color": "黑色/ MÀU ĐEN", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 4, "n070": null},
    {"fabric": "OJ07382A", "shade": "P149252_17", "color": "灰粉紅 XÁM HỒNG", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P149924_06", "color": "灰紅XÁM ĐỎ", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P153162_16", "color": "酒紫MÀU TÍM RƯỢU VANG", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P159629_17", "color": "灰藍 XÁM XANH", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P175516_06", "color": "寶藍MÀU XANH HOÀNG GIA", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P179384_05", "color": "淡紫紅MÀU ĐỎ TÍM NHẠT", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P179450_16", "color": "淺灰藍MÀU XANH XÁM NHẠT", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P179452_11", "color": "石杏 MÀU MƠ", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P183517_09", "color": "灰綠 XÁM-XANH", "d060": 19.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 19.6, "total": 19.6, "rounds": 1.1, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P189733_07", "color": "水粉紅NƯỚC HỒNG", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ07382A", "shade": "P190165_04", "color": "灰河藍SÔNG XANH XÁM", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P198317_02", "color": "暗雀藍XANH ĐẬM", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P199371_04", "color": "酒紫MÀU TÍM RƯỢU VANG", "d060": 6.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.5, "total": 6.5, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P202014_02", "color": "卡其MÀU KAKI", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ07382A", "shade": "P202732_03", "color": "灰色XÁM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},

    // ---- OJ07763A (1) ----
    {"fabric": "OJ07763A", "shade": "P177893_01", "color": "寶藍", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},

    // ---- OJ08050A (1) ----
    {"fabric": "OJ08050A", "shade": "P159199_01", "color": "黑 MAU DEN", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- OJ08247A (3) ----
    {"fabric": "OJ08247A", "shade": "P184920_01", "color": "深灰/MÀU XÁM ĐẬM", "d060": 6.2, "d070": 12.8, "w060": "P80", "w070": "P80", "mtotal": 18, "total": 19, "rounds": 1.1, "n060": 173, "n070": 123},
    {"fabric": "OJ08247A", "shade": "P184920_02", "color": "深灰/MÀU XÁM ĐẬM", "d060": 6.7, "d070": 12.6, "w060": "P80", "w070": "P80", "mtotal": 18, "total": 19.3, "rounds": 1.1, "n060": 113, "n070": 71},
    {"fabric": "OJ08247A", "shade": "P198024_01", "color": "灰色的/GRAY", "d060": 6.4, "d070": 12, "w060": "P80", "w070": "P80", "mtotal": 17.4, "total": 18.4, "rounds": 1.2, "n060": 82, "n070": 51},

    // ---- OJ08248A (18) ----
    {"fabric": "OJ08248A", "shade": "P172743_02", "color": "灰綠/GREEN", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.8, "total": 13.4, "rounds": 1.6, "n060": 17, "n070": null},
    {"fabric": "OJ08248A", "shade": "P195883_01", "color": "米白/ TRẮNG GẠO", "d060": 8.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.3, "total": 8.7, "rounds": 2.6, "n060": 26, "n070": null},
    {"fabric": "OJ08248A", "shade": "P195883_02", "color": "米白/ TRẮNG GẠO", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "OJ08248A", "shade": "P195883_03", "color": "米白/ TRẮNG GẠO", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "OJ08248A", "shade": "P197722_01", "color": "蓝色的/BLUE", "d060": 12.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.2, "total": 12.3, "rounds": 1.8, "n060": 28, "n070": null},
    {"fabric": "OJ08248A", "shade": "P197723_01", "color": "黑色/BLACK", "d060": 15.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 14, "total": 15.4, "rounds": 1.4, "n060": 177, "n070": null},
    {"fabric": "OJ08248A", "shade": "P198042_01", "color": "灰绿/BEIGE", "d060": 13.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.1, "total": 13.8, "rounds": 1.6, "n060": 34, "n070": null},
    {"fabric": "OJ08248A", "shade": "P206382_01", "color": "深宝蓝/NAVY", "d060": 13.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.6, "total": 13.5, "rounds": 1.6, "n060": 85, "n070": null},
    {"fabric": "OJ08248A", "shade": "P206384_01", "color": "深灰/DARK GRAY", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ08248A", "shade": "P206488_01", "color": "卡其/KHAKI", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "OJ08248A", "shade": "P206489_01", "color": "深棕/DARK BROWN", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ08248A", "shade": "P207928_01", "color": "卡其/BEIGE", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "OJ08248A", "shade": "P207928_02", "color": "卡其/BEIGE", "d060": 12.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.7, "total": 12.2, "rounds": 1.8, "n060": 66, "n070": null},
    {"fabric": "OJ08248A", "shade": "P208163_01", "color": "中灰/GRAY", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OJ08248A", "shade": "P208163_02", "color": "中灰/GRAY", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "OJ08248A", "shade": "P208163_03", "color": "中灰/GRAY", "d060": 13.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 13.1, "rounds": 1.7, "n060": 56, "n070": null},
    {"fabric": "OJ08248A", "shade": "P208897_01", "color": "浅蓝/LIGHT BLUE", "d060": 7.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 6.5, "total": 7.1, "rounds": 3.2, "n060": 11, "n070": null},
    {"fabric": "OJ08248A", "shade": "P209677_02", "color": "淺藍/BLUE", "d060": 9.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 9, "total": 9.5, "rounds": 2.4, "n060": 10, "n070": null},

    // ---- OJ08349A (13) ----
    {"fabric": "OJ08349A", "shade": "P167379_20", "color": "中灰/MÀU XÁM VỪA", "d060": 13, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.8, "total": 13, "rounds": 1.7, "n060": 176, "n070": null},
    {"fabric": "OJ08349A", "shade": "P168533_10", "color": "宝蓝/MÀU XANH THAN", "d060": 13.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 13.5, "rounds": 1.6, "n060": 160, "n070": null},
    {"fabric": "OJ08349A", "shade": "P171931_01", "color": "暗酒紫 MÀU TÍM RƯỢU VANG ĐẬM", "d060": 13.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 13, "total": 13.7, "rounds": 1.6, "n060": 26, "n070": null},
    {"fabric": "OJ08349A", "shade": "P172126_01", "color": "褐色/NATURAL", "d060": 13.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 13, "total": 13.8, "rounds": 1.6, "n060": 117, "n070": null},
    {"fabric": "OJ08349A", "shade": "P172186_01", "color": "灰綠XÁM XANH", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "OJ08349A", "shade": "P172186_02", "color": "灰綠XÁM XANH", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 13.4, "rounds": 1.6, "n060": 17, "n070": null},
    {"fabric": "OJ08349A", "shade": "P172981_02", "color": "酒啡红/ DARK BROWN", "d060": 13.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.5, "total": 13.6, "rounds": 1.6, "n060": 96, "n070": null},
    {"fabric": "OJ08349A", "shade": "P173026_01", "color": "杏黃杏黃MÀU VÀNG MƠ", "d060": 10.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.7, "total": 10.9, "rounds": 2.1, "n060": 29, "n070": null},
    {"fabric": "OJ08349A", "shade": "P186615_01", "color": "黑/MÀU ?EN", "d060": 15.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.6, "total": 15.1, "rounds": 1.4, "n060": 703, "n070": null},
    {"fabric": "OJ08349A", "shade": "P195916_01", "color": "宝蓝/BLUE", "d060": 13.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.5, "total": 13.9, "rounds": 1.6, "n060": 96, "n070": null},
    {"fabric": "OJ08349A", "shade": "P200876_01", "color": "灰兰/BLUE", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "OJ08349A", "shade": "P200879_01", "color": "深棕/BROWN", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "OJ08349A", "shade": "P208698_01", "color": "夜寶藍 MÀU XANH HOÀNG GIA SẪM", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 6, "n070": null},

    // ---- OJ08633A (1) ----
    {"fabric": "OJ08633A", "shade": "PSBLH", "color": "半漂 TAY TRANG", "d060": 2.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 2.2, "total": 2.2, "rounds": 10.8, "n060": 1, "n070": null},

    // ---- OJ08824A (1) ----
    {"fabric": "OJ08824A", "shade": "P175662_03", "color": "黑 MÀU ĐEN", "d060": 5.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.8, "total": 5.8, "rounds": 4, "n060": 1, "n070": null},

    // ---- OJ09074A (1) ----
    {"fabric": "OJ09074A", "shade": "P189204_11", "color": "黑 MAU DEN", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},

    // ---- OJ09107A (11) ----
    {"fabric": "OJ09107A", "shade": "C119289_34", "color": "白 MAU TRANG", "d060": 6.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.7, "total": 6.7, "rounds": 3.4, "n060": 4, "n070": null},
    {"fabric": "OJ09107A", "shade": "P141994_20", "color": "深灰 MAU XÁM", "d060": 14, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 4, "n070": null},
    {"fabric": "OJ09107A", "shade": "P147022_22", "color": "淺灰MÀU XÁM NHẠT", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 4, "n070": null},
    {"fabric": "OJ09107A", "shade": "P156585_06", "color": "深湖綠 HỒ XANH SÂU THẲM", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 3, "n070": null},
    {"fabric": "OJ09107A", "shade": "P160826_50", "color": "黑 MAU DEN", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 5, "n070": null},
    {"fabric": "OJ09107A", "shade": "P188711_10", "color": "夜藍XANH LAM ĐẬM", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 4, "n070": null},
    {"fabric": "OJ09107A", "shade": "P194526_06", "color": "深啡 NÂU ĐẬM", "d060": 13.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 4, "n070": null},
    {"fabric": "OJ09107A", "shade": "P196376_03", "color": "啡橙 NÂU CÀ PHÊ", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "OJ09107A", "shade": "P204052_03", "color": "灰紫TÍM XÁM", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "OJ09107A", "shade": "P204215_03", "color": "淺灰綠XÁM XANH LÁ NHẠT", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "OJ09107A", "shade": "P206205_03", "color": "灰藍XÁM XANH", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 2, "n070": null},

    // ---- OJ09326A (1) ----
    {"fabric": "OJ09326A", "shade": "P203995_01", "color": "宝蓝/NAVY", "d060": 6.7, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 16, "total": 16, "rounds": 1.4, "n060": 1, "n070": 1},

    // ---- OJ13084A (10) ----
    {"fabric": "OJ13084A", "shade": "C189434_01", "color": "白 MAU TRANG", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 9, "n070": null},
    {"fabric": "OJ13084A", "shade": "P198679_01", "color": "寶藍ĐÁ SAPPHIRE", "d060": 15.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "OJ13084A", "shade": "P198679_02", "color": "寶藍 XANH HOÀNG GIA", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "OJ13084A", "shade": "P198680_01", "color": "藍色MÀU XANH DA TRỜI", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "OJ13084A", "shade": "P198851_01", "color": "煙灰TRO TÀN", "d060": 12.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.5, "total": 12.5, "rounds": 1.8, "n060": 6, "n070": null},
    {"fabric": "OJ13084A", "shade": "P203605_01", "color": "米白TRẮNG NHẠT", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "OJ13084A", "shade": "P203606_01", "color": "暗灰藍 MÀU XANH XÁM ĐẬM", "d060": 5.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.7, "total": 5.7, "rounds": 4.1, "n060": 1, "n070": null},
    {"fabric": "OJ13084A", "shade": "P203606_02", "color": "暗灰藍 XÁM XANH ĐẬM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OJ13084A", "shade": "P203607_01", "color": "水藍 MÀU CHÀM", "d060": 15.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "OJ13084A", "shade": "YABLHWT", "color": "任意漂白 MAU TRANG", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 2, "n070": null},

    // ---- OQ03380A (3) ----
    {"fabric": "OQ03380A", "shade": "P186615_11", "color": "黑色 MÀU DEN", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 4, "n070": null},
    {"fabric": "OQ03380A", "shade": "P209686_02", "color": "黑 MÀU ĐEN", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "OQ03380A", "shade": "P210939_01", "color": "米白TRẮNG NGÀ", "d060": 5.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.7, "total": 5.7, "rounds": 4.1, "n060": 1, "n070": null},

    // ---- OR04498A (1) ----
    {"fabric": "OR04498A", "shade": "P158581_08", "color": "黑ĐEN", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 2, "n070": null},

    // ---- OR05750A (15) ----
    {"fabric": "OR05750A", "shade": "C189489_02", "color": "白TRẮNG", "d060": 9.4, "d070": 5.4, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 9, "n070": 7},
    {"fabric": "OR05750A", "shade": "P06A095_05", "color": "欖綠- XANH Ô LIU", "d060": 9.8, "d070": 9.9, "w060": "中位数", "w070": "中位数", "mtotal": 19.7, "total": 19.7, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OR05750A", "shade": "P118780_04", "color": "橙色-MÀU CAM", "d060": 12.4, "d070": 11.3, "w060": "中位数", "w070": "中位数", "mtotal": 23.7, "total": 23.7, "rounds": 0.9, "n060": 5, "n070": 4},
    {"fabric": "OR05750A", "shade": "P134940_07", "color": "藏蓝色- XANH NAVY", "d060": 9.4, "d070": 8.1, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR05750A", "shade": "P200262_02", "color": "黑 MAU DEN", "d060": 9.8, "d070": 7.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.4, "total": 17.4, "rounds": 1.2, "n060": 6, "n070": 9},
    {"fabric": "OR05750A", "shade": "P200263_02", "color": "棕啡CÀ PHÊ NÂU", "d060": 10.8, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 19.8, "total": 19.8, "rounds": 1.1, "n060": 3, "n070": 5},
    {"fabric": "OR05750A", "shade": "P200264_02", "color": "灰綠XÁM XANH", "d060": 9.4, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 18.2, "total": 18.2, "rounds": 1.2, "n060": 4, "n070": 5},
    {"fabric": "OR05750A", "shade": "P203956_03", "color": "浅绿 MÀU XANH", "d060": 7.8, "d070": 7, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR05750A", "shade": "P208954_02", "color": "棕色 MÀU NÂU", "d060": 13.5, "d070": 10.3, "w060": "中位数", "w070": "中位数", "mtotal": 23.8, "total": 23.8, "rounds": 0.9, "n060": 5, "n070": 6},
    {"fabric": "OR05750A", "shade": "P208956_02", "color": "藏蓝色 MÀU XANH", "d060": 9.4, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 18.4, "total": 18.4, "rounds": 1.2, "n060": 4, "n070": 3},
    {"fabric": "OR05750A", "shade": "P209990_02", "color": "紫紅 ĐỎ THẪM", "d060": 11.2, "d070": 5, "w060": "中位数", "w070": "中位数", "mtotal": 16.2, "total": 16.2, "rounds": 1.3, "n060": 2, "n070": 2},
    {"fabric": "OR05750A", "shade": "P209992_02", "color": "茶啡 MÀU CAFE", "d060": 15, "d070": 10.1, "w060": "中位数", "w070": "中位数", "mtotal": 25.1, "total": 25.1, "rounds": 0.8, "n060": 1, "n070": 1},
    {"fabric": "OR05750A", "shade": "P209993_02", "color": "深啡 NÂU ĐẬM", "d060": 11.2, "d070": 12, "w060": "中位数", "w070": "中位数", "mtotal": 23.2, "total": 23.2, "rounds": 0.9, "n060": 1, "n070": 3},
    {"fabric": "OR05750A", "shade": "P209995_02", "color": "淺藍 XANH NHẠT", "d060": 7.7, "d070": 5.8, "w060": "中位数", "w070": "中位数", "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 3, "n070": 2},
    {"fabric": "OR05750A", "shade": "P209996_02", "color": "深紫 TÍM ĐẬM", "d060": 11, "d070": 10.9, "w060": "中位数", "w070": "中位数", "mtotal": 21.9, "total": 21.9, "rounds": 0.9, "n060": 1, "n070": 1},

    // ---- OR05890A (23) ----
    {"fabric": "OR05890A", "shade": "C136854_01", "color": "白/TRẮNG", "d060": 10.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.4, "total": 10.7, "rounds": 2.1, "n060": 18, "n070": null},
    {"fabric": "OR05890A", "shade": "P131315_31", "color": "黑/MÀU ĐEN", "d060": 10.7, "d070": 9.8, "w060": "P80", "w070": "P80", "mtotal": 19.1, "total": 20.5, "rounds": 1, "n060": 17, "n070": 12},
    {"fabric": "OR05890A", "shade": "P132467_03", "color": "深玫紅/RED", "d060": 8.8, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.4, "total": 17.4, "rounds": 1.2, "n060": 3, "n070": 5},
    {"fabric": "OR05890A", "shade": "P141994_03", "color": "深灰", "d060": 8.7, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 2, "n070": 2},
    {"fabric": "OR05890A", "shade": "P141994_15", "color": "深灰XÁM ĐẬM", "d060": 9.8, "d070": 12.8, "w060": "P80", "w070": "P80", "mtotal": 19.6, "total": 22.6, "rounds": 0.9, "n060": 15, "n070": 16},
    {"fabric": "OR05890A", "shade": "P147022_18", "color": "淺灰/LIGHT GRAY", "d060": 8.7, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 17.7, "total": 17.7, "rounds": 1.2, "n060": 5, "n070": 6},
    {"fabric": "OR05890A", "shade": "P152247_12", "color": "暗綠/DARK GREEN", "d060": 8.4, "d070": 10.1, "w060": "中位数", "w070": "中位数", "mtotal": 18.5, "total": 18.5, "rounds": 1.1, "n060": 9, "n070": 8},
    {"fabric": "OR05890A", "shade": "P156577_05", "color": "灰紅/PINK", "d060": 9.2, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 16.6, "total": 16.6, "rounds": 1.3, "n060": 2, "n070": 1},
    {"fabric": "OR05890A", "shade": "P184874_05", "color": "深玫紅/RED", "d060": 8.1, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 16.9, "total": 16.9, "rounds": 1.3, "n060": 3, "n070": 2},
    {"fabric": "OR05890A", "shade": "P185820_02", "color": "灰綠", "d060": 8.6, "d070": 9.1, "w060": "中位数", "w070": "中位数", "mtotal": 17.7, "total": 17.7, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR05890A", "shade": "P188711_05", "color": "夜藍/NAVY", "d060": 9.1, "d070": 8.9, "w060": "P80", "w070": "P80", "mtotal": 16.6, "total": 18, "rounds": 1.2, "n060": 11, "n070": 11},
    {"fabric": "OR05890A", "shade": "P188715_02", "color": "酒啡", "d060": 8.3, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 5, "n070": 5},
    {"fabric": "OR05890A", "shade": "P188912_08", "color": "霧灰/LIGHT PURPLE", "d060": 8.2, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 16.4, "total": 16.4, "rounds": 1.3, "n060": 4, "n070": 5},
    {"fabric": "OR05890A", "shade": "P188979_03", "color": "深灰藍", "d060": 7.8, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 17, "total": 17, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR05890A", "shade": "P189220_03", "color": "灰藍MÀU XÁM XANH", "d060": 9.7, "d070": 6.4, "w060": "中位数", "w070": "中位数", "mtotal": 16.1, "total": 16.1, "rounds": 1.3, "n060": 2, "n070": 1},
    {"fabric": "OR05890A", "shade": "P192134_02", "color": "深欖綠", "d060": 8.3, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.9, "total": 17.9, "rounds": 1.2, "n060": 2, "n070": 2},
    {"fabric": "OR05890A", "shade": "P193377_07", "color": "卡其/BROWN", "d060": 8.4, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 5, "n070": 3},
    {"fabric": "OR05890A", "shade": "P193802_02", "color": "青灰/LIGHT GREEN", "d060": 7.7, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 16.1, "total": 16.1, "rounds": 1.3, "n060": 5, "n070": 4},
    {"fabric": "OR05890A", "shade": "P198045_02", "color": "淡綠/CREAM", "d060": 7.5, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.3, "total": 15.3, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR05890A", "shade": "P198379_02", "color": "茶啡/BROWN", "d060": 6.6, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 16, "total": 16, "rounds": 1.4, "n060": 2, "n070": 1},
    {"fabric": "OR05890A", "shade": "P198380_02", "color": "灰藍/BLUE", "d060": 8.9, "d070": 6.2, "w060": "中位数", "w070": "中位数", "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 1, "n070": 2},
    {"fabric": "OR05890A", "shade": "P198381_02", "color": "灰紫/PURPLE", "d060": 8.2, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 2, "n070": 2},
    {"fabric": "OR05890A", "shade": "P203081_02", "color": "杏黄/YELLOW", "d060": 8.2, "d070": 6.6, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 4, "n070": 4},

    // ---- OR06080A (9) ----
    {"fabric": "OR06080A", "shade": "P181471_03", "color": "米杏 MÀU MƠ", "d060": 6.6, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 2, "n070": 1},
    {"fabric": "OR06080A", "shade": "P182806_02", "color": "黑色 MÀU ĐEN", "d060": 5.4, "d070": 6.3, "w060": "中位数", "w070": "中位数", "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 7, "n070": 8},
    {"fabric": "OR06080A", "shade": "P182806_13", "color": "黑色 ĐEN", "d060": 7.9, "d070": 6.9, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 2, "n070": 2},
    {"fabric": "OR06080A", "shade": "P198505_02", "color": "寶藍/ MÀU XANH", "d060": 7.4, "d070": 7.2, "w060": "中位数", "w070": "中位数", "mtotal": 14.6, "total": 14.6, "rounds": 1.5, "n060": 5, "n070": 5},
    {"fabric": "OR06080A", "shade": "P198506_02", "color": "米白/ MÀU TRẮNG", "d060": 4.9, "d070": 5.9, "w060": "中位数", "w070": "中位数", "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 8, "n070": 5},
    {"fabric": "OR06080A", "shade": "P198506_06", "color": "米白MÀU TRẮNG NGÀ", "d060": 5.5, "d070": 5.7, "w060": "中位数", "w070": "中位数", "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 2, "n070": 3},
    {"fabric": "OR06080A", "shade": "P198507_02", "color": "卡其 MÀU DA", "d060": 6.8, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 6, "n070": 5},
    {"fabric": "OR06080A", "shade": "P198508_02", "color": "橙紅/ MÀU ĐỎ", "d060": 10.2, "d070": 8.9, "w060": "中位数", "w070": "中位数", "mtotal": 19.1, "total": 19.1, "rounds": 1.1, "n060": 4, "n070": 3},
    {"fabric": "OR06080A", "shade": "P204772_03", "color": "欖綠 - XANH OLIU", "d060": 7.1, "d070": 8.5, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 3, "n070": 3},

    // ---- OR06142A (86) ----
    {"fabric": "OR06142A", "shade": "C189283_04", "color": "漂白THUỐC TẨY", "d060": 6.6, "d070": 4.2, "w060": "中位数", "w070": "中位数", "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "C189283_07", "color": "THUỐC TẨY", "d060": 7.6, "d070": 4.8, "w060": "P80", "w070": "P80", "mtotal": 11, "total": 12.4, "rounds": 1.8, "n060": 36, "n070": 21},
    {"fabric": "OR06142A", "shade": "C189283_07", "color": "漂白THUỐC TẨY", "d060": 6.9, "d070": 3.1, "w060": "中位数", "w070": "中位数", "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": 2},
    {"fabric": "OR06142A", "shade": "C189420_02", "color": "漂白/MÀU TRẮNG", "d060": 6.6, "d070": 6.1, "w060": "中位数", "w070": "中位数", "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "P116211_05", "color": "粉红 - MÀU HỒNG", "d060": 6.7, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 14.5, "total": 14.5, "rounds": 1.5, "n060": 2, "n070": 1},
    {"fabric": "OR06142A", "shade": "P154897_04", "color": "棕色-MÀU NÂU", "d060": 8, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 7, "n070": 6},
    {"fabric": "OR06142A", "shade": "P176772_03", "color": "蓝色 - MÀU XANH", "d060": 6.7, "d070": 7.2, "w060": "中位数", "w070": "中位数", "mtotal": 13.9, "total": 13.9, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P180232_06", "color": "黄色-MÀU VÀNG", "d060": 6.3, "d070": 6.8, "w060": "中位数", "w070": "中位数", "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P188539_08", "color": "黑色ĐEN", "d060": 6.5, "d070": 8.1, "w060": "中位数", "w070": "中位数", "mtotal": 14.6, "total": 14.6, "rounds": 1.5, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "P192050_06", "color": "黑色ĐEN", "d060": 7.5, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 16.8, "total": 16.8, "rounds": 1.3, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "P192050_11", "color": "黑ĐEN", "d060": 8.3, "d070": 8.1, "w060": "P80", "w070": "P80", "mtotal": 15.2, "total": 16.4, "rounds": 1.3, "n060": 24, "n070": 19},
    {"fabric": "OR06142A", "shade": "P192472_04", "color": "大红MÀU ĐỎ", "d060": 7.6, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.2, "total": 17.2, "rounds": 1.2, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "P193838_02", "color": "深啡NÂU SẪM", "d060": 8.2, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 16.9, "total": 16.9, "rounds": 1.3, "n060": 7, "n070": 5},
    {"fabric": "OR06142A", "shade": "P193843_02", "color": "宝蓝ĐÁ SAPHIA", "d060": 7.4, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 16.2, "total": 16.2, "rounds": 1.3, "n060": 5, "n070": 5},
    {"fabric": "OR06142A", "shade": "P194687_02", "color": "浅蓝MÀU XANH NHẠT", "d060": 5.8, "d070": 6.2, "w060": "中位数", "w070": "中位数", "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 7, "n070": 7},
    {"fabric": "OR06142A", "shade": "P194688_02", "color": "灰紫XÁM TÍM", "d060": 7.1, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.9, "total": 15.9, "rounds": 1.4, "n060": 5, "n070": 4},
    {"fabric": "OR06142A", "shade": "P195620_03", "color": "藏蓝色- XANH NAVY", "d060": 8.1, "d070": 10.4, "w060": "中位数", "w070": "中位数", "mtotal": 18.5, "total": 18.5, "rounds": 1.1, "n060": 3, "n070": 5},
    {"fabric": "OR06142A", "shade": "P195992_02", "color": "啡色/ NÂU", "d060": 7.5, "d070": 9.8, "w060": "中位数", "w070": "中位数", "mtotal": 17.3, "total": 17.3, "rounds": 1.2, "n060": 8, "n070": 7},
    {"fabric": "OR06142A", "shade": "P196022_02", "color": "棕色/MÀU NÂU", "d060": 7.3, "d070": 10.9, "w060": "中位数", "w070": "中位数", "mtotal": 18.2, "total": 18.2, "rounds": 1.2, "n060": 4, "n070": 4},
    {"fabric": "OR06142A", "shade": "P196023_02", "color": "奶色/MÀU KEM", "d060": 6.2, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 14.4, "total": 14.4, "rounds": 1.5, "n060": 4, "n070": 3},
    {"fabric": "OR06142A", "shade": "P197649_10", "color": "梅紅 MÀU ĐỎ", "d060": 12.2, "d070": 10.9, "w060": "中位数", "w070": "中位数", "mtotal": 23.1, "total": 23.1, "rounds": 0.9, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P198285_02", "color": "粉紫 /MÀU HỒNG", "d060": 6.2, "d070": 8.5, "w060": "中位数", "w070": "中位数", "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200012_04", "color": "粉红色- MÀU HỒNG", "d060": 6.9, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 4, "n070": 4},
    {"fabric": "OR06142A", "shade": "P200016_02", "color": "绿色 MÀU XANH LÁ", "d060": 8.7, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.3, "total": 17.3, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200036_02", "color": "米杏/MÀU TỰ NHIÊN", "d060": 3.4, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200038_02", "color": "青绿/MÀU XANH LÁ", "d060": 8.4, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 17.4, "total": 17.4, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200039_02", "color": "雀兰/MÀU XANH DƯƠNG", "d060": 7.1, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 15.3, "total": 15.3, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200041_02", "color": "草绿/MÀU XANH LÁ", "d060": 8, "d070": 9.1, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200042_02", "color": "棕色/MÀU NÂU ĐẬM", "d060": 9.6, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 19.6, "total": 19.6, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200043_02", "color": "宝蓝/MÀU XANH ĐEN", "d060": 7.4, "d070": 9.1, "w060": "中位数", "w070": "中位数", "mtotal": 16.5, "total": 16.5, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200044_02", "color": "深灰色/MÀU XÁM ĐẬM", "d060": 7.7, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200094_01", "color": "黑色 ĐEN", "d060": 6.6, "d070": 7.5, "w060": "中位数", "w070": "中位数", "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "P200095_01", "color": "深湖绿 XANH ĐẬM", "d060": 7.7, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 17, "total": 17, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200095_02", "color": "深绿色/XANH LÁ ĐẬM", "d060": 7.8, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200097_02", "color": "蓝色/XANH DƯƠNG", "d060": 7.6, "d070": 7.9, "w060": "中位数", "w070": "中位数", "mtotal": 15.5, "total": 15.5, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200098_01", "color": "红色/ĐỎ", "d060": 8.1, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200099_01", "color": "深蓝 XANH ĐẬM / XANH NAVY", "d060": 8, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 16.8, "total": 16.8, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200102_01", "color": "酒红 ĐỎ RƯỢU VANG / ĐỎ ĐÔ", "d060": 9.8, "d070": 11.1, "w060": "中位数", "w070": "中位数", "mtotal": 20.9, "total": 20.9, "rounds": 1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200103_01", "color": "深湖绿 XANH NGỌC ĐẬM", "d060": 8.8, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200250_03", "color": "橙色MÀU CAM", "d060": 10.9, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 19.6, "total": 19.6, "rounds": 1.1, "n060": 3, "n070": 3},
    {"fabric": "OR06142A", "shade": "P200252_03", "color": "雀兰HOA LAN", "d060": 7.4, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 4, "n070": 6},
    {"fabric": "OR06142A", "shade": "P200254_03", "color": "中啡TRUNG KHÁNH", "d060": 9.5, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 18.9, "total": 18.9, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200327_01", "color": "酒红 MÀU RƯỢU VANG ĐỎ", "d060": 8.7, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 17, "total": 17, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P200550_01", "color": "灰粉色 MAU HONG XAM", "d060": 6.2, "d070": 7.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P201476_03", "color": "米白 MÀU TRẮNG", "d060": 7.7, "d070": 6.2, "w060": "中位数", "w070": "中位数", "mtotal": 13.9, "total": 13.9, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P201894_02", "color": "宝蓝 - XANH LAM ĐẬM", "d060": 6.7, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P201919_01", "color": "深藍/XANH NAVY", "d060": 7.6, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 16.2, "total": 16.2, "rounds": 1.3, "n060": 1, "n070": 2},
    {"fabric": "OR06142A", "shade": "P202018_02", "color": "浅灰绿 - XÁM XANH NHẠT", "d060": 6.2, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 14.6, "total": 14.6, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P202206_02", "color": "粉 紫 MÀU HỒNG", "d060": 6.3, "d070": 8.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P202247_06", "color": "浅蓝色- XANH DƯƠNG NHẠT", "d060": 6.6, "d070": 7.6, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 5, "n070": 4},
    {"fabric": "OR06142A", "shade": "P202664_03", "color": "黑 MÀU ĐEN", "d060": 7.2, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.5, "total": 14.5, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P202811_01", "color": "米白- TRẮNG NGÀ", "d060": 6.5, "d070": 6, "w060": "中位数", "w070": "中位数", "mtotal": 12.5, "total": 12.5, "rounds": 1.8, "n060": 3, "n070": 3},
    {"fabric": "OR06142A", "shade": "P202812_01", "color": "宝蓝  MÀU XANH LAM NGỌC", "d060": 7.3, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 17, "total": 17, "rounds": 1.3, "n060": 6, "n070": 6},
    {"fabric": "OR06142A", "shade": "P203683_04", "color": "XANH LAM ĐẬM 寶藍", "d060": 7, "d070": 10.1, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P203684_04", "color": "暗紅 ĐỎ SẪM", "d060": 10.5, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 19.7, "total": 19.7, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P203778_02", "color": "淡水綠 MAU XANH NHAT", "d060": 7.1, "d070": 8, "w060": "中位数", "w070": "中位数", "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 7, "n070": 6},
    {"fabric": "OR06142A", "shade": "P204275_02", "color": "寶藍 MÀU XANH NAVY", "d060": 8, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204345_04", "color": "淺黃 MAU VANG", "d060": 6.6, "d070": 6.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 5, "n070": 5},
    {"fabric": "OR06142A", "shade": "P204346_02", "color": "淺灰綠 MAU XANH", "d060": 6.5, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204347_02", "color": "灰藍 MAU XANH", "d060": 6.9, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 6, "n070": 3},
    {"fabric": "OR06142A", "shade": "P204348_04", "color": "粉 紅 MAU HONG", "d060": 6.8, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 7, "n070": 7},
    {"fabric": "OR06142A", "shade": "P204349_02", "color": "灰紫 MAU TIM", "d060": 8.1, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 5, "n070": 4},
    {"fabric": "OR06142A", "shade": "P204350_02", "color": "暗綠 MAU DEN", "d060": 6.9, "d070": 9.8, "w060": "中位数", "w070": "中位数", "mtotal": 16.7, "total": 16.7, "rounds": 1.3, "n060": 2, "n070": 2},
    {"fabric": "OR06142A", "shade": "P204350_02", "color": "暗綠 XANH LÁ ĐẬM", "d060": 8.7, "d070": 10.1, "w060": "中位数", "w070": "中位数", "mtotal": 18.8, "total": 18.8, "rounds": 1.1, "n060": 4, "n070": 3},
    {"fabric": "OR06142A", "shade": "P204351_02", "color": "灰紫 MAU TIM", "d060": 7.7, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 15.9, "total": 15.9, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204421_03", "color": "MÀU GAO 米色", "d060": 6.1, "d070": 6.1, "w060": "中位数", "w070": "中位数", "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204422_03", "color": "MÀU MƠ NHẠT 浅杏", "d060": 6, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204423_03", "color": "暗藍 XANH ĐẬM", "d060": 7.2, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204442_01", "color": "酒紫 MÀU RƯỢU", "d060": 10, "d070": 7.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204445_02", "color": "灰欖綠 MÀU NÂU", "d060": 9.1, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 18.5, "total": 18.5, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P204661_02", "color": "寶藍 XANH LAM ĐẬM", "d060": 8.8, "d070": 9.8, "w060": "中位数", "w070": "中位数", "mtotal": 18.6, "total": 18.6, "rounds": 1.1, "n060": 5, "n070": 5},
    {"fabric": "OR06142A", "shade": "P204748_01", "color": "淺黃 MÀU VÀNG NHẠT", "d060": 4.6, "d070": 6, "w060": "中位数", "w070": "中位数", "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P206588_02", "color": "寶藍-MÀU XANH THAN", "d060": 7.9, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.3, "total": 17.3, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P208700_02", "color": "淡黃 VÀNG NHẠT", "d060": 6.4, "d070": 5.6, "w060": "中位数", "w070": "中位数", "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P208701_02", "color": "紫紅 TÍM ĐỎ", "d060": 7, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 15.3, "total": 15.3, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P208703_02", "color": "深紅 ĐỎ SẪM", "d060": 9.8, "d070": 7.9, "w060": "中位数", "w070": "中位数", "mtotal": 17.7, "total": 17.7, "rounds": 1.2, "n060": 3, "n070": 3},
    {"fabric": "OR06142A", "shade": "P208704_02", "color": "欖綠 XANH Ô LIU", "d060": 10.1, "d070": 14.4, "w060": "中位数", "w070": "中位数", "mtotal": 24.5, "total": 24.5, "rounds": 0.8, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P208705_02", "color": "茶綠 XANH TRÀ", "d060": 7.2, "d070": 10.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.6, "total": 17.6, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P208706_02", "color": "暗灰綠 XÁM XANH ĐẬM", "d060": 10, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 19.7, "total": 19.7, "rounds": 1.1, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P208708_02", "color": "深啡 NÂU SẪM", "d060": 7.6, "d070": 8.9, "w060": "中位数", "w070": "中位数", "mtotal": 16.5, "total": 16.5, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P209803_02", "color": "酒紫 MÀU RƯỢU", "d060": 10, "d070": 8, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P209804_02", "color": "灰藍 MAU XANH", "d060": 6.7, "d070": 5.9, "w060": "中位数", "w070": "中位数", "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P209805_02", "color": "深紫色 MÀU TÍM ĐẬM", "d060": 8.8, "d070": 6.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.5, "total": 15.5, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P209806_02", "color": "浅紫色 MÀU TÍM NHẠT", "d060": 6.6, "d070": 8.4, "w060": "中位数", "w070": "中位数", "mtotal": 15, "total": 15, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P209807_02", "color": "紫色 MÀU TÍM", "d060": 8.1, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 18.1, "total": 18.1, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06142A", "shade": "P211176_02", "color": "浅灰 XÁM NH?T", "d060": 6, "d070": 7.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 1, "n070": 1},

    // ---- OR06186A (1) ----
    {"fabric": "OR06186A", "shade": "YABLHWT", "color": "任意漂白 MAU TRANG", "d060": 5.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.4, "total": 5.4, "rounds": 4.3, "n060": 1, "n070": null},

    // ---- OR06190A (1) ----
    {"fabric": "OR06190A", "shade": "YABLHWT", "color": "任意漂白 MAU TRANG", "d060": 6.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.1, "total": 6.1, "rounds": 3.8, "n060": 1, "n070": null},

    // ---- OR06195A (12) ----
    {"fabric": "OR06195A", "shade": "C119289_33", "color": "白  MAU TRANG", "d060": 9.8, "d070": 3.4, "w060": "P80", "w070": "中位数", "mtotal": 13, "total": 13.2, "rounds": 1.7, "n060": 10, "n070": 7},
    {"fabric": "OR06195A", "shade": "P141994_19", "color": "深灰XÁM ĐẬM", "d060": 9.4, "d070": 10.7, "w060": "中位数", "w070": "中位数", "mtotal": 20.1, "total": 20.1, "rounds": 1, "n060": 8, "n070": 7},
    {"fabric": "OR06195A", "shade": "P147022_21", "color": "淺灰 MAU XAM", "d060": 9, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 18.5, "total": 18.5, "rounds": 1.1, "n060": 3, "n070": 3},
    {"fabric": "OR06195A", "shade": "P156585_05", "color": "深湖綠 XANH HỒ SÂU", "d060": 9.3, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 18.8, "total": 18.8, "rounds": 1.1, "n060": 3, "n070": 2},
    {"fabric": "OR06195A", "shade": "P160826_49", "color": "黑ĐEN", "d060": 11.3, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 18.6, "total": 18.6, "rounds": 1.1, "n060": 6, "n070": 6},
    {"fabric": "OR06195A", "shade": "P188711_09", "color": "夜藍XANH LAM ĐẬM", "d060": 9.8, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 3, "n070": 5},
    {"fabric": "OR06195A", "shade": "P194526_05", "color": "深啡NÂU SẪM", "d060": 8.9, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 18.1, "total": 18.1, "rounds": 1.2, "n060": 2, "n070": 4},
    {"fabric": "OR06195A", "shade": "P196376_02", "color": "啡橙CAM NÂU", "d060": 8.8, "d070": 6.8, "w060": "中位数", "w070": "中位数", "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 2, "n070": 2},
    {"fabric": "OR06195A", "shade": "P204052_02", "color": "灰紫 MÀU H?NG", "d060": 8.8, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.4, "total": 17.4, "rounds": 1.2, "n060": 3, "n070": 3},
    {"fabric": "OR06195A", "shade": "P204215_02", "color": "淺灰綠 XÁM XANH LÁ NHẠT", "d060": 9, "d070": 8.3, "w060": "中位数", "w070": "中位数", "mtotal": 17.3, "total": 17.3, "rounds": 1.2, "n060": 2, "n070": 3},
    {"fabric": "OR06195A", "shade": "P206205_02", "color": "灰藍 XÁM XANH", "d060": 8.5, "d070": 6.7, "w060": "中位数", "w070": "中位数", "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "OR06195A", "shade": "P210073_03", "color": "酒紅MÀU ĐỎ RƯỢU VANG", "d060": 9, "d070": 14.8, "w060": "中位数", "w070": "中位数", "mtotal": 23.8, "total": 23.8, "rounds": 0.9, "n060": 1, "n070": 1},

    // ---- OR06217A (10) ----
    {"fabric": "OR06217A", "shade": "C189434_01", "color": "白 MAU TRANG", "d060": 5.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.2, "total": 5.2, "rounds": 4.5, "n060": 4, "n070": null},
    {"fabric": "OR06217A", "shade": "P198679_01", "color": "寶藍ĐÁ SAPPHIRE", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 3, "n070": null},
    {"fabric": "OR06217A", "shade": "P198679_02", "color": "寶藍 XANH HOÀNG GIA", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "OR06217A", "shade": "P198680_01", "color": "藍色MÀU XANH DA TRỜI", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "OR06217A", "shade": "P198851_01", "color": "煙灰TRO TÀN", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "OR06217A", "shade": "P203605_01", "color": "米白TRẮNG NHẠT", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "OR06217A", "shade": "P203606_01", "color": "暗灰藍 MÀU XANH XÁM ĐẬM", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OR06217A", "shade": "P203606_02", "color": "暗灰藍 XÁM XANH ĐẬM", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "OR06217A", "shade": "P203607_01", "color": "水藍 MÀU CHÀM", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "OR06217A", "shade": "P208156_02", "color": "灰河藍 XÁM XANH", "d060": 14.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.3, "total": 14.3, "rounds": 1.5, "n060": 2, "n070": null},

    // ---- OR06221A (1) ----
    {"fabric": "OR06221A", "shade": "P200639_01", "color": "MAU DEN", "d060": 4.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.9, "total": 4.9, "rounds": 4.7, "n060": 1, "n070": null},

    // ---- OR06293A (7) ----
    {"fabric": "OR06293A", "shade": "P06A095_04", "color": "欖綠-XANH Ô LIU", "d060": 7.6, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 16.6, "total": 16.6, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06293A", "shade": "P06A228_04", "color": "酒红色-ĐỎ RƯỢU VANG", "d060": 7.3, "d070": 7.5, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "OR06293A", "shade": "P123085_03", "color": "深棕色-MÀU NÂU ĐÂM", "d060": 7.6, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 17, "total": 17, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06293A", "shade": "P134933_15", "color": "砖红-MÀU CAM ĐẬM", "d060": 8.1, "d070": 9, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "OR06293A", "shade": "P134937_05", "color": "棕色-MÀU NÂU", "d060": 8, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "OR06293A", "shade": "P176772_05", "color": "蓝色-XANH DƯƠNG", "d060": 15.9, "d070": 6, "w060": "中位数", "w070": "中位数", "mtotal": 21.9, "total": 21.9, "rounds": 0.9, "n060": 1, "n070": 1},
    {"fabric": "OR06293A", "shade": "P200262_02", "color": "黑 MAU DEN", "d060": 8.5, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 16.2, "total": 16.2, "rounds": 1.3, "n060": 1, "n070": 1},

    // ---- OS02842A (1) ----
    {"fabric": "OS02842A", "shade": "P198322_02", "color": "米白 MAU TRANG GAO", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 1, "n070": null},

    // ---- QH00090A (1) ----
    {"fabric": "QH00090A", "shade": "P206699_01", "color": "麻灰色/DARK GRAY", "d060": 6.4, "d070": 12.1, "w060": "中位数", "w070": "中位数", "mtotal": 18.5, "total": 18.5, "rounds": 1.1, "n060": 1, "n070": 1},

    // ---- QJ15249A (1) ----
    {"fabric": "QJ15249A", "shade": "C137396_02", "color": "漂白/TRẮNG", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},

    // ---- QJ15283A (1) ----
    {"fabric": "QJ15283A", "shade": "P153363_40", "color": "黑/BLACK", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},

    // ---- QJH0034A (1) ----
    {"fabric": "QJH0034A", "shade": "P188938_01", "color": "夜藍NIGHT BLUE/暗藍DARK BLUE", "d060": 5.2, "d070": 11.1, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 1, "n070": 1},

    // ---- QJH0037A (3) ----
    {"fabric": "QJH0037A", "shade": "P206111_01", "color": "黑/中灰 ĐEN/XÁM VỪA", "d060": 4.6, "d070": 11.9, "w060": "中位数", "w070": "中位数", "mtotal": 16.5, "total": 16.5, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "QJH0037A", "shade": "P206112_01", "color": "酒紫/暗紫 TÍM RƯỢU VANG/TÍM ĐẬM", "d060": 3.9, "d070": 11.3, "w060": "中位数", "w070": "中位数", "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "QJH0037A", "shade": "P206114_01", "color": "暗藍/灰藍XANH ĐẬM / XANH XÁM", "d060": 3.9, "d070": 11.6, "w060": "中位数", "w070": "中位数", "mtotal": 15.5, "total": 15.5, "rounds": 1.4, "n060": 1, "n070": 1},

    // ---- RC02593A (2) ----
    {"fabric": "RC02593A", "shade": "P108260_88", "color": "肉杏", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "RC02593A", "shade": "P181443_17", "color": "黑", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": null},

    // ---- RC05616A (21) ----
    {"fabric": "RC05616A", "shade": "C130513_88", "color": "白", "d060": 5.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.1, "total": 5.1, "rounds": 4.6, "n060": 4, "n070": null},
    {"fabric": "RC05616A", "shade": "P108260_45", "color": "肉杏", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P109782_38", "color": "灰水藍", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P120411_77", "color": "咖啡", "d060": 18.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 17.4, "total": 18.3, "rounds": 1.2, "n060": 12, "n070": null},
    {"fabric": "RC05616A", "shade": "P126503_42", "color": "淺粉紅", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 7, "n070": null},
    {"fabric": "RC05616A", "shade": "P126580_77", "color": "黑", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P133368_80", "color": "深紅", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 7, "n070": null},
    {"fabric": "RC05616A", "shade": "P136277_62", "color": "浅驼", "d060": 14, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.5, "total": 14, "rounds": 1.6, "n060": 19, "n070": null},
    {"fabric": "RC05616A", "shade": "P138033_48", "color": "深啡", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P142021_49", "color": "啡色", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "RC05616A", "shade": "P143849_04", "color": "寶藍", "d060": 14.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.4, "total": 14.4, "rounds": 1.5, "n060": 2, "n070": null},
    {"fabric": "RC05616A", "shade": "P146111_25", "color": "肉色", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 4, "n070": null},
    {"fabric": "RC05616A", "shade": "P153323_17", "color": "鮮紅", "d060": 15.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.4, "total": 15.4, "rounds": 1.4, "n060": 2, "n070": null},
    {"fabric": "RC05616A", "shade": "P158035_14", "color": "深紫紅", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 2, "n070": null},
    {"fabric": "RC05616A", "shade": "P171996_10", "color": "肉杏", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "RC05616A", "shade": "P181443_54", "color": "黑", "d060": 14, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.7, "total": 14, "rounds": 1.6, "n060": 49, "n070": null},
    {"fabric": "RC05616A", "shade": "P186858_10", "color": "深紅", "d060": 12.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P192623_06", "color": "紫玫紅", "d060": 14.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.5, "total": 14.5, "rounds": 1.5, "n060": 5, "n070": null},
    {"fabric": "RC05616A", "shade": "P201665_14", "color": "深綠", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P205392_07", "color": "桃粉紅", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "RC05616A", "shade": "P207400_14", "color": "紫紅", "d060": 14, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 3, "n070": null},

    // ---- RC06018A (1) ----
    {"fabric": "RC06018A", "shade": "P175122_11", "color": "基础黑", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 2, "n070": null},

    // ---- RC06318A (4) ----
    {"fabric": "RC06318A", "shade": "P197856_01", "color": "黑", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 6, "n070": null},
    {"fabric": "RC06318A", "shade": "P204011_01", "color": "宝蓝", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 4, "n070": null},
    {"fabric": "RC06318A", "shade": "P204012_01", "color": "榄绿", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "RC06318A", "shade": "P204013_01", "color": "卡其", "d060": 14.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.6, "total": 14.6, "rounds": 1.5, "n060": 2, "n070": null},

    // ---- RS01490A (2) ----
    {"fabric": "RS01490A", "shade": "P108260_72", "color": "肉杏", "d060": 6.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.9, "total": 6.9, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "RS01490A", "shade": "P125056_03", "color": "淺粉紅", "d060": 5.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.5, "total": 5.5, "rounds": 4.2, "n060": 4, "n070": null},

    // ---- RT00245A (8) ----
    {"fabric": "RT00245A", "shade": "C137691_18", "color": "白", "d060": 3.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 3.9, "total": 3.9, "rounds": 6, "n060": 4, "n070": null},
    {"fabric": "RT00245A", "shade": "P108260_54", "color": "肉杏", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "RT00245A", "shade": "P126580_30", "color": "黑", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "RT00245A", "shade": "P136277_27", "color": "浅驼", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "RT00245A", "shade": "P187101_10", "color": "杏肉", "d060": 13.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "RT00245A", "shade": "P193538_10", "color": "紫藍", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "RT00245A", "shade": "P193571_11", "color": "酒紅", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "RT00245A", "shade": "P194899_08", "color": "寶藍", "d060": 14.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": null},

    // ---- RT00311A (2) ----
    {"fabric": "RT00311A", "shade": "C137691_18", "color": "白", "d060": 4.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.2, "total": 4.2, "rounds": 5.6, "n060": 2, "n070": null},
    {"fabric": "RT00311A", "shade": "P126580_30", "color": "黑", "d060": 13.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 2, "n070": null},

    // ---- TI01444A (1) ----
    {"fabric": "TI01444A", "shade": "P181443_44", "color": "黑 MAU DEN", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 6, "n070": null},

    // ---- TJ14658A (8) ----
    {"fabric": "TJ14658A", "shade": "C137691_34", "color": "白 MÀU TR?NG", "d060": 5.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.4, "total": 5.4, "rounds": 4.3, "n060": 2, "n070": null},
    {"fabric": "TJ14658A", "shade": "P103074_14", "color": "熒光淺橙MÀU CAM HUỲNH QUANG", "d060": 16.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.7, "total": 16.7, "rounds": 1.3, "n060": 4, "n070": null},
    {"fabric": "TJ14658A", "shade": "P136277_76", "color": "浅驼MÀU LẠC ĐÀ NHẠT", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 8, "n070": null},
    {"fabric": "TJ14658A", "shade": "P171996_13", "color": "肉杏 MÀU MO", "d060": 10.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.1, "total": 10.4, "rounds": 2.2, "n060": 13, "n070": null},
    {"fabric": "TJ14658A", "shade": "P171997_20", "color": "咖啡CÀ PHÊ", "d060": 16.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 4, "n070": null},
    {"fabric": "TJ14658A", "shade": "P181443_66", "color": "黑ĐEN", "d060": 12.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.9, "total": 12.9, "rounds": 1.7, "n060": 14, "n070": null},
    {"fabric": "TJ14658A", "shade": "P187290_23", "color": "寶藍 MÀU XANH HOÀNG GIA", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "TJ14658A", "shade": "P192678_10", "color": "淺灰 MÀU XÁM NHẠT", "d060": 11.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.9, "total": 11.9, "rounds": 1.9, "n060": 2, "n070": null},

    // ---- VAT0026A (7) ----
    {"fabric": "VAT0026A", "shade": "C189227_03", "color": "白/ MÀU TRẮNG", "d060": 6.6, "d070": 6.3, "w060": "中位数", "w070": "中位数", "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 3, "n070": 2},
    {"fabric": "VAT0026A", "shade": "P197567_01", "color": "淺紫MÀU TÍM NHẠT", "d060": 7.3, "d070": 10.7, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "VAT0026A", "shade": "P197980_01", "color": "紅褐色NÂU ĐỎ", "d060": 6.3, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "VAT0026A", "shade": "P197981_01", "color": "米杏/ MÀU MƠ", "d060": 7.2, "d070": 6.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "VAT0026A", "shade": "P198406_01", "color": "淺藍MÀU XANH NHẠT", "d060": 7.4, "d070": 6.3, "w060": "中位数", "w070": "中位数", "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "VAT0026A", "shade": "P198407_01", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 6.8, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 14.5, "total": 14.5, "rounds": 1.5, "n060": 2, "n070": 2},
    {"fabric": "VAT0026A", "shade": "P198408_01", "color": "淺黃VÀNG NHẠT", "d060": 7.3, "d070": 6.4, "w060": "中位数", "w070": "中位数", "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 1, "n070": 1},

    // ---- VJ06593A (6) ----
    {"fabric": "VJ06593A", "shade": "P124348_06", "color": "深紅ĐỎ ĐẬM", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "VJ06593A", "shade": "P124893_75", "color": "黑ĐEN", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "VJ06593A", "shade": "P136044_11", "color": "宝蓝 MÀU XANH", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 4, "n070": null},
    {"fabric": "VJ06593A", "shade": "P192464_02", "color": "酒紅 MÀU ĐỎ RƯỢU VANG", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "VJ06593A", "shade": "P192813_01", "color": "深綠 MÀU XANH ĐẬM", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 2, "n070": null},
    {"fabric": "VJ06593A", "shade": "P198043_01", "color": "紫枚紅TÍM ĐỎ", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},

    // ---- VJ09749A (1) ----
    {"fabric": "VJ09749A", "shade": "P181443_07", "color": "黑/MÀU ĐEN", "d060": 17.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 15.2, "total": 17.1, "rounds": 1.3, "n060": 18, "n070": null},

    // ---- VJ09749G (3) ----
    {"fabric": "VJ09749G", "shade": "P205467_02", "color": "淺藍", "d060": 13.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.2, "total": 13.2, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "VJ09749G", "shade": "P206258_02", "color": "淺水藍", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "VJ09749G", "shade": "PSBLH_83", "color": "半漂", "d060": 5.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.9, "total": 5.9, "rounds": 3.9, "n060": 1, "n070": null},

    // ---- VJ12070A (23) ----
    {"fabric": "VJ12070A", "shade": "C137711_09", "color": "白 MÀU TRẮNG", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 7, "n070": null},
    {"fabric": "VJ12070A", "shade": "P120463_13", "color": "黑ĐEN", "d060": 9.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.2, "total": 9.7, "rounds": 2.3, "n060": 22, "n070": null},
    {"fabric": "VJ12070A", "shade": "P123113_15", "color": "寶藍ĐÁ SAPPHIRE", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 9, "n070": null},
    {"fabric": "VJ12070A", "shade": "P126626_04", "color": "粉紫紅 TI´M NHAT", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P151555_06", "color": "粉紅 MAU HONG", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "VJ12070A", "shade": "P153537_02", "color": "粉綠 HỒNG XANH", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P168462_04", "color": "淺桃紅MÀU HỒNG NHẠT", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P168463_02", "color": "大紅MÀU ĐỎ TƯƠI", "d060": 14.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.5, "total": 14.5, "rounds": 1.5, "n060": 2, "n070": null},
    {"fabric": "VJ12070A", "shade": "P168465_03", "color": "暗綠MÀU XANH ĐẬM", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P168466_02", "color": "淺紫 MÀU TÍM NHẠT", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P168467_05", "color": "巧克力 SÔCÔLA", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P168469_01", "color": "紫藍TÍM XANH", "d060": 13.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.3, "total": 13.3, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182488_01", "color": "欖綠XANH Ô LIU", "d060": 13.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.9, "total": 13.9, "rounds": 1.6, "n060": 2, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182492_01", "color": "玫紅 HOA HỒNG ĐỎ", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182494_01", "color": "酒紅RƯỢU VANG ĐỎ", "d060": 13.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 3, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182495_01", "color": "玫紅 MAU HONG", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182496_01", "color": "樹綠 MÀU XANH", "d060": 14.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182498_01", "color": "天藍 MÀU XANH DA TRỜI", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182499_01", "color": "中藍 XANH LAM TRUNG BÌNH", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182501_02", "color": "磚橙 GẠCH CAM", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182502_01", "color": "淺橙 MÀU CAM NHẠT", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "VJ12070A", "shade": "P182641_04", "color": "酒紫紅RƯỢU VANG TÍM", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 5, "n070": null},
    {"fabric": "VJ12070A", "shade": "P183237_01", "color": "欖綠 XANH Ô LIU", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},

    // ---- VJ13554A (5) ----
    {"fabric": "VJ13554A", "shade": "C137588_01", "color": "白/TRẮNG", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 7, "n070": null},
    {"fabric": "VJ13554A", "shade": "P177871_01", "color": "湖水藍HỒ XANH", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "VJ13554A", "shade": "P183110_01", "color": "粉紅", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "VJ13554A", "shade": "P195863_01", "color": "浅灰蓝 MÀU XANH DƯƠNG NHẠT", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "VJ13554A", "shade": "P198199_01", "color": "灰卡其 MÀU KAKI XÁM", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 2, "n070": null},

    // ---- VJ13555A (1) ----
    {"fabric": "VJ13555A", "shade": "P177004_01", "color": "黑色/ MÀU ĐEN", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},

    // ---- VJ13595A (1) ----
    {"fabric": "VJ13595A", "shade": "P197077_01", "color": "黑ĐEN", "d060": 16.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.1, "total": 16.1, "rounds": 1.3, "n060": 2, "n070": null},

    // ---- VJ14572A (1) ----
    {"fabric": "VJ14572A", "shade": "P197077_01", "color": "黑ĐEN", "d060": 15.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.3, "total": 15.3, "rounds": 1.4, "n060": 9, "n070": null},

    // ---- VN02335A (5) ----
    {"fabric": "VN02335A", "shade": "P190372_01", "color": "深寶藍/ MÀU XANH", "d060": 11.1, "d070": 9.4, "w060": "中位数", "w070": "中位数", "mtotal": 20.5, "total": 20.5, "rounds": 1, "n060": 1, "n070": 1},
    {"fabric": "VN02335A", "shade": "P197330_01", "color": "黑/ MÀU ĐEN", "d060": 10.2, "d070": 8.6, "w060": "中位数", "w070": "中位数", "mtotal": 18.8, "total": 18.8, "rounds": 1.1, "n060": 2, "n070": 3},
    {"fabric": "VN02335A", "shade": "P197546_01", "color": "深灰藍/XÁM XANH ĐẬM", "d060": 11, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 21, "total": 21, "rounds": 1, "n060": 1, "n070": 1},
    {"fabric": "VN02335A", "shade": "P197567_01", "color": "淺紫MÀU TÍM NHẠT", "d060": 8.6, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 18.1, "total": 18.1, "rounds": 1.2, "n060": 1, "n070": 1},
    {"fabric": "VN02335A", "shade": "P197807_01", "color": "墨綠/MÀU XANH ĐẬM", "d060": 10.6, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 20.2, "total": 20.2, "rounds": 1, "n060": 1, "n070": 1},

    // ---- VR03463A (9) ----
    {"fabric": "VR03463A", "shade": "P119197_06", "color": "淺膚DA SÁNG", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "VR03463A", "shade": "P120463_16", "color": "黑 MÀU ĐEN", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 6, "n070": null},
    {"fabric": "VR03463A", "shade": "P123113_18", "color": "寶藍 MÀU XANH", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 5, "n070": null},
    {"fabric": "VR03463A", "shade": "P157466_02", "color": "褐色MÀU NÂU", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "VR03463A", "shade": "P157467_02", "color": "褐灰 NÂU XÁM", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "VR03463A", "shade": "P157470_03", "color": "銹紅MÀU ĐỎ GỈ", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "VR03463A", "shade": "P157471_02", "color": "茶啡 MÀU NÂU", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 2, "n070": null},
    {"fabric": "VR03463A", "shade": "P158620_02", "color": "淺灰紅XÁM NHẠT-ĐỎ", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "VR03463A", "shade": "P182509_03", "color": "鮮紅MÀU ĐỎ TƯƠI", "d060": 20.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 20.2, "total": 20.2, "rounds": 1, "n060": 2, "n070": null},

    // ---- VR03466A (1) ----
    {"fabric": "VR03466A", "shade": "C137711_12", "color": "白  MÀU TRẮNG", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 6, "n070": null},

    // ---- YH00064A (2) ----
    {"fabric": "YH00064A", "shade": "P193341_01", "color": "黑/ ÐEN", "d060": 6.1, "d070": 10.4, "w060": "中位数", "w070": "中位数", "mtotal": 16.5, "total": 16.5, "rounds": 1.3, "n060": 6, "n070": 5},
    {"fabric": "YH00064A", "shade": "P203499_02", "color": "浅紫/PURPLE", "d060": 7.3, "d070": 10.7, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 5, "n070": 5},

    // ---- YH00065A (1) ----
    {"fabric": "YH00065A", "shade": "P201788_07", "color": "麻灰色/DARK GRAY", "d060": 8.4, "d070": 12.6, "w060": "中位数", "w070": "中位数", "mtotal": 21, "total": 21, "rounds": 1, "n060": 6, "n070": 3},

    // ---- ZA02786A (1) ----
    {"fabric": "ZA02786A", "shade": "P144664_03", "color": "中灰 MAU XAM", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},

    // ---- ZA03348A (1) ----
    {"fabric": "ZA03348A", "shade": "C137089_40", "color": "白 MÀU TRẮNG", "d060": 5.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.9, "total": 5.9, "rounds": 3.9, "n060": 1, "n070": null},

    // ---- ZA03426A (9) ----
    {"fabric": "ZA03426A", "shade": "P180164_03", "color": "粉紅 MÀU HỒNG", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P199015_01", "color": "寶藍XANH HOÀNG GIA", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P202326_03", "color": "米白TRẮNG NGÀ", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P205524_01", "color": "紫紅 MÀU ĐỎ TÍM", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P205985_07", "color": "深紫 TÍM ĐẬM", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P211041_01", "color": "淺黃 MÀU VÀNG NHẠT", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P211042_01", "color": "粉紅 MÀU HỒNG", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P212455_01", "color": "深红ĐỎ SẪM", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZA03426A", "shade": "P212457_01", "color": "暗藍MÀU XANH ĐẬM", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},

    // ---- ZA03448A (61) ----
    {"fabric": "ZA03448A", "shade": "C189283_05", "color": "漂白THUỐC TẨY", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "C189283_06", "color": "漂白  THUỐC TẨY", "d060": 9, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.1, "total": 9, "rounds": 2.5, "n060": 64, "n070": null},
    {"fabric": "ZA03448A", "shade": "C189420_01", "color": "漂白/MÀU TRẮNG", "d060": 6.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.2, "total": 6.2, "rounds": 3.7, "n060": 8, "n070": null},
    {"fabric": "ZA03448A", "shade": "P106320_04", "color": "橄榄- MÀU OLIVE", "d060": 15.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P154897_03", "color": "棕色-MÀU NÂU", "d060": 16.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 16.4, "total": 16.5, "rounds": 1.3, "n060": 13, "n070": null},
    {"fabric": "ZA03448A", "shade": "P180232_05", "color": "黄色-MÀU VÀNG", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P187827_05", "color": "宝蓝/MÀU XANH DƯƠNG", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P188536_03", "color": "米白TRẮNG ĐỤC", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZA03448A", "shade": "P188539_07", "color": "黑色ĐEN", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P191610_03", "color": "暗绿XANH ĐẬM", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P191611_02", "color": "卡其MÀU KAKI", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "ZA03448A", "shade": "P192050_07", "color": "黑色ĐEN", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "ZA03448A", "shade": "P192050_10", "color": "黑ĐEN", "d060": 13, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.2, "total": 13, "rounds": 1.7, "n060": 88, "n070": null},
    {"fabric": "ZA03448A", "shade": "P193838_01", "color": "深啡NÂU SẪM", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.5, "total": 13.4, "rounds": 1.6, "n060": 18, "n070": null},
    {"fabric": "ZA03448A", "shade": "P193843_01", "color": "宝蓝ĐÁ SAPHIA", "d060": 14.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.4, "total": 14.8, "rounds": 1.5, "n060": 11, "n070": null},
    {"fabric": "ZA03448A", "shade": "P194687_01", "color": "浅蓝MÀU XANH NHẠT", "d060": 11.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.9, "total": 11.5, "rounds": 1.9, "n060": 15, "n070": null},
    {"fabric": "ZA03448A", "shade": "P194688_01", "color": "灰紫XÁM TÍM", "d060": 14.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.7, "total": 14.4, "rounds": 1.5, "n060": 14, "n070": null},
    {"fabric": "ZA03448A", "shade": "P195620_02", "color": "藏蓝色- XANH NAVY", "d060": 15.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.4, "total": 15.2, "rounds": 1.4, "n060": 13, "n070": null},
    {"fabric": "ZA03448A", "shade": "P195620_04", "color": "藏蓝色- XANH NAVY", "d060": 14, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 2, "n070": null},
    {"fabric": "ZA03448A", "shade": "P195992_01", "color": "啡色/ NAU", "d060": 15, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15, "total": 15, "rounds": 1.5, "n060": 8, "n070": null},
    {"fabric": "ZA03448A", "shade": "P196022_01", "color": "棕色/MÀU NÂU", "d060": 16.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 15.9, "total": 16.7, "rounds": 1.3, "n060": 20, "n070": null},
    {"fabric": "ZA03448A", "shade": "P196023_01", "color": "奶色/MÀU KEM", "d060": 14, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.1, "total": 14, "rounds": 1.6, "n060": 15, "n070": null},
    {"fabric": "ZA03448A", "shade": "P198285_01", "color": "粉紫 /MÀU HỒNG", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 3, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200012_03", "color": "粉红色- MÀU HỒNG", "d060": 14.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.2, "total": 14.7, "rounds": 1.5, "n060": 10, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200036_01", "color": "米杏/MÀU TỰ NHIÊN", "d060": 17.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200037_01", "color": "黄色MÀU VÀNG", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200038_01", "color": "青绿MÀU XANH LÁ", "d060": 14.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.3, "total": 14.3, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200039_01", "color": "雀兰HOA LAN", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200040_01", "color": "绿色MÀU XANH LÁ", "d060": 15.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200041_01", "color": "草绿CỎ XANH", "d060": 14.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200249_04", "color": "暗紫红MÀU TÍM ĐẬM", "d060": 15.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.7, "total": 15.7, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200250_04", "color": "橙色MÀU CAM", "d060": 14.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.6, "total": 14.2, "rounds": 1.5, "n060": 10, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200251_04", "color": "卡其灰MÀU XÁM KAKI", "d060": 13.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.7, "total": 13.7, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200252_04", "color": "雀兰HOA LAN", "d060": 14.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.9, "total": 14.1, "rounds": 1.6, "n060": 13, "n070": null},
    {"fabric": "ZA03448A", "shade": "P200254_04", "color": "中啡TRUNG KHÁNH", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P201822_03", "color": "酒红 - ĐỎ RƯỢU VANG", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P201894_01", "color": "宝蓝 - XANH LAM ĐẬM", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P201895_01", "color": "深绿 - XANH LỤC ĐẬM", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P202247_05", "color": "浅蓝色- XANH DƯƠNG NHẠT", "d060": 12.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 12.9, "rounds": 1.7, "n060": 12, "n070": null},
    {"fabric": "ZA03448A", "shade": "P203778_01", "color": "淡水綠 MAU XANH NHAT", "d060": 14.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.6, "total": 14.2, "rounds": 1.5, "n060": 13, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204345_01", "color": "淺黃 MAU VANG", "d060": 11.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.6, "total": 11.9, "rounds": 1.9, "n060": 16, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204347_01", "color": "灰藍 MAU XANH", "d060": 12.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.8, "total": 12.1, "rounds": 1.8, "n060": 12, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204348_01", "color": "粉 紅 MAU HONG", "d060": 12.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.7, "total": 12.9, "rounds": 1.7, "n060": 11, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204349_01", "color": "灰紫 MAU TIM", "d060": 14.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 14, "total": 14.7, "rounds": 1.5, "n060": 11, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204350_01", "color": "暗綠 MAU XANH LÁ ĐẬM", "d060": 17, "d070": null, "w060": "P80", "w070": null, "mtotal": 15.3, "total": 17, "rounds": 1.3, "n060": 18, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204351_01", "color": "淺灰 MAU XAM", "d060": 12.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P204661_01", "color": "寶藍 XANH LAM ĐẬM", "d060": 15.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.6, "total": 15.6, "rounds": 1.4, "n060": 18, "n070": null},
    {"fabric": "ZA03448A", "shade": "P206501_01", "color": "肉杏色 MÀU MƠ", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P208700_01", "color": "淡黃 VÀNG NHẠT", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P208701_01", "color": "紫紅 TÍM ĐỎ", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P208703_01", "color": "深紅 ĐỎ SẪM", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P208704_01", "color": "欖綠 XANH Ô LIU", "d060": 16.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.9, "total": 16.9, "rounds": 1.3, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P208706_01", "color": "暗灰綠 XÁM XANH ĐẬM", "d060": 14.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.3, "total": 14.3, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P208708_01", "color": "深啡 NÂU SẪM", "d060": 15.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.5, "total": 15.5, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P209803_01", "color": "酒紫 MÀU RƯỢU", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P209804_01", "color": "灰藍 MAU XANH", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P209805_01", "color": "深紫色 MÀU TÍM ĐẬM", "d060": 12.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.5, "total": 12.5, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P209806_03", "color": "浅紫色 MÀU TÍM NHẠT", "d060": 13.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.6, "total": 13.6, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P209807_01", "color": "紫色 MÀU TÍM", "d060": 14.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P211176_01", "color": "浅灰  MÀU XÁM NHẠT", "d060": 12.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZA03448A", "shade": "P211177_01", "color": "橄榄绿 XANH Ô LIU", "d060": 13.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 1, "n070": null},

    // ---- ZA03478A (1) ----
    {"fabric": "ZA03478A", "shade": "P175662_03", "color": "黑 MÀU ĐEN", "d060": 6.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.2, "total": 6.2, "rounds": 3.7, "n060": 1, "n070": null},

    // ---- ZA03493A (1) ----
    {"fabric": "ZA03493A", "shade": "P207256_01", "color": "夜寶藍 XANH SAPPHIRE ĐẬM", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 3, "n070": null},

    // ---- ZA03494A (55) ----
    {"fabric": "ZA03494A", "shade": "P194607_02", "color": "黑色 MAU DEN", "d060": 10, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.4, "total": 10, "rounds": 2.3, "n060": 76, "n070": null},
    {"fabric": "ZA03494A", "shade": "P200659_03", "color": "米白 MAU TRANG", "d060": 8.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.8, "total": 8.6, "rounds": 2.6, "n060": 76, "n070": null},
    {"fabric": "ZA03494A", "shade": "P200781_02", "color": "淡蓝 MAU XANH", "d060": 9, "d070": null, "w060": "P80", "w070": null, "mtotal": 8, "total": 9, "rounds": 2.5, "n060": 62, "n070": null},
    {"fabric": "ZA03494A", "shade": "P201848_01", "color": "淺黃 MAU VANG", "d060": 8.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.2, "total": 8.8, "rounds": 2.6, "n060": 18, "n070": null},
    {"fabric": "ZA03494A", "shade": "P201849_01", "color": "寶藍 MAU XANH", "d060": 10.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.8, "total": 10.4, "rounds": 2.2, "n060": 22, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204611_01", "color": "米白 TRẮNG NGÀ", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 6, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204612_01", "color": "棕色 - MÀU NÂU", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204612_01", "color": "浅紫色 - MÀU NÂU", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204612_01", "color": "深棕 NÂU ĐẬM", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204613_01", "color": "浅绿 XANH NHẠT", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204662_01", "color": "浅粉红 ĐỎ NHẠT", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 3, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204663_01", "color": "鹅黄色 VÀNG", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204665_01", "color": "宝兰 MÀU XANH LAM", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204666_01", "color": "浅桃红 HỒNG NHẠT", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204668_01", "color": "浅兰 MÀU XANH NHẠT", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204669_01", "color": "浅灰红 MÀU HỒNG XAM", "d060": 10.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.7, "total": 10.7, "rounds": 2.1, "n060": 11, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204671_01", "color": "深灰兰 XANH XÁM ĐẬM", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 7, "n070": null},
    {"fabric": "ZA03494A", "shade": "P204792_01", "color": "酒红 MAU DO RUOU VANG", "d060": 10.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.9, "total": 10.9, "rounds": 2.1, "n060": 10, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206530_01", "color": "橙色 -MÀU CAM", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 4, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206530_01", "color": "鲜红 - MÀU ĐỎ TƯƠI", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206531_01", "color": "芥子色 - MÀU VÀNG ĐẬM", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206532_01", "color": "榄绿-MÀU XANH O LIU", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206532_02", "color": "橄榄绿 - MÀU OLIVE", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 4, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206533_01", "color": "浅紫-MÀU TÍM NHẠT", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206534_01", "color": "浅粉紫-MÀU TÍM HỒNG NHẠT", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206535_01", "color": "宝蓝- MÀU XANH THAN", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P206535_01", "color": "藏青色- MÀU NAVY", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 4, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209174_02", "color": "宝蓝 XANH HOÀNG GIA", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209176_01", "color": "啡色 NÂU", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209186_01", "color": "卡其MÀU KAKI", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209187_01", "color": "淡黃 VÀNG NHẠT", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209188_01", "color": "淺黃 VÀNG SÁNG", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209189_01", "color": "淺藍 XANH DƯƠNG NHẠT", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209190_01", "color": "灰紫 TÍM XÁM", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209920_01", "color": "米白 TRẮNG NGÀ", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209921_01", "color": "桃紅 HỒNG ĐÀO", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209923_01", "color": "酒紫 TÍM RƯỢU VANG", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P209925_01", "color": "欖綠XANH Ô LIU", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211593_01", "color": "粉紅 - HỒNG", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211594_01", "color": "暗藍 XANH DƯƠNG ĐẬM", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211595_01", "color": "酒紅 ĐỎ RƯỢU", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211596_01", "color": "中啡 NÂU NHẠT", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211597_01", "color": "淺卡其 KAKI NHẠT", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211598_01", "color": "灰藍綠 XÁM XANH", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211599_01", "color": "暗紅 HỒNG ĐẬM", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211600_01", "color": "深啡 NÂU", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211601_01", "color": "卡其 KAKI", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211602_01", "color": "淺黃 VÀNG NHẠT", "d060": 6.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.7, "total": 6.7, "rounds": 3.4, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211603_01", "color": "卡其 KAKI", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211604_01", "color": "桃肉 - MÀU HỒNG ĐÀO", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211605_01", "color": "淡藍 XANH DƯƠNG NHẠT", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211606_01", "color": "暗藍 XANH DƯƠNG ĐẬM", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211747_01", "color": "橙粉色 MÀU HỒNG CAM", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211748_01", "color": "绿色 MÀU XANH LÁ", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZA03494A", "shade": "P211749_01", "color": "浅紫色 MÀU TÍM NHẠT", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},

    // ---- ZA03573A (1) ----
    {"fabric": "ZA03573A", "shade": "P193400_01", "color": "黑 MAU TRANG", "d060": 7.4, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 1, "n070": 1},

    // ---- ZA03619A (1) ----
    {"fabric": "ZA03619A", "shade": "P200659_03", "color": "米白 MAU TRANG", "d060": 5.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.2, "total": 5.2, "rounds": 4.5, "n060": 1, "n070": null},

    // ---- ZB03291A (16) ----
    {"fabric": "ZB03291A", "shade": "P181471_02", "color": "米杏 MÀU BE", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZB03291A", "shade": "P182806_01", "color": "黑色 MÀU ĐEN", "d060": 7.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.2, "total": 7.6, "rounds": 3, "n060": 15, "n070": null},
    {"fabric": "ZB03291A", "shade": "P182806_12", "color": "黑色 ĐEN", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 5, "n070": null},
    {"fabric": "ZB03291A", "shade": "P192846_01", "color": "寶藍 MAU XANH", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P198505_01", "color": "寶藍 MÀU XANH", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 8, "n070": null},
    {"fabric": "ZB03291A", "shade": "P198506_01", "color": "米白 MÀU TRẮNG", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 8, "n070": null},
    {"fabric": "ZB03291A", "shade": "P198506_05", "color": "米白 TRẮNG NGÀ", "d060": 6.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.8, "total": 6.8, "rounds": 3.4, "n060": 4, "n070": null},
    {"fabric": "ZB03291A", "shade": "P198507_01", "color": "卡其 MÀU DA", "d060": 11.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.8, "total": 11.6, "rounds": 1.9, "n060": 10, "n070": null},
    {"fabric": "ZB03291A", "shade": "P198508_01", "color": "橙紅 MÀU ĐỎ", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 5, "n070": null},
    {"fabric": "ZB03291A", "shade": "P200568_01", "color": "深棕 NÂU ĐẬM", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P200569_01", "color": "深湖绿 XANH NGỌC ĐẬM / XANH HỒ ĐẬ", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P200570_01", "color": "暗紫 TÍM THAN / TÍM SẪM", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P200575_01", "color": "中灰 XÁM TRUNG TÍNH", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P200576_01", "color": "酒红 ĐỎ RƯỢU VANG / ĐỎ ĐÔ", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P200577_01", "color": "米白 TRẮNG KEM / TRẮNG NGÀ", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZB03291A", "shade": "P204772_02", "color": "欖綠 - XANH OLIU", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 4, "n070": null},

    // ---- ZB03461A (20) ----
    {"fabric": "ZB03461A", "shade": "C189489_01", "color": "白 TRẮNG", "d060": 9.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.3, "total": 9.5, "rounds": 2.4, "n060": 16, "n070": null},
    {"fabric": "ZB03461A", "shade": "P06A095_03", "color": "欖綠-XANH Ô LIU", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "ZB03461A", "shade": "P06A228_03", "color": "酒红色-ĐỎ RƯỢU VANG", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P107720_08", "color": "枯綠-MÀU XANH RÊU", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P118780_02", "color": "橙色-MÀU CAM", "d060": 11.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.5, "total": 11.2, "rounds": 2, "n060": 11, "n070": null},
    {"fabric": "ZB03461A", "shade": "P123085_02", "color": "砖红-MÀU NÂU ĐÂM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P134933_14", "color": "深橙色-MÀU CAM ĐẬM", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P134937_04", "color": "棕色-MÀU NÂU", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P134940_04", "color": "藏蓝色- XANH NAVY", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P200261_01", "color": "米白 MAU TRANG", "d060": 3.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 3.8, "total": 3.8, "rounds": 6.2, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P200262_01", "color": "黑 MAU DEN", "d060": 9.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 9, "total": 9.6, "rounds": 2.4, "n060": 16, "n070": null},
    {"fabric": "ZB03461A", "shade": "P200263_01", "color": "棕啡CÀ PHÊ NÂU", "d060": 13.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 10, "total": 13.2, "rounds": 1.7, "n060": 10, "n070": null},
    {"fabric": "ZB03461A", "shade": "P200264_01", "color": "灰綠 MAU XANH", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 9, "n070": null},
    {"fabric": "ZB03461A", "shade": "P208954_01", "color": "棕色 MÀU NÂU", "d060": 14.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.8, "total": 14.3, "rounds": 1.5, "n060": 11, "n070": null},
    {"fabric": "ZB03461A", "shade": "P208956_01", "color": "藏蓝色 MÀU XANH", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 8, "n070": null},
    {"fabric": "ZB03461A", "shade": "P209990_01", "color": "紫紅 ĐỎ THẪM", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P209991_01", "color": "卡其 MÀU KAKI", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P209993_01", "color": "深啡 NÂU ĐẬM", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P209994_01", "color": "暗绿 XANH LÁ CÂY ĐẬM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZB03461A", "shade": "P209995_01", "color": "淺藍 XANH NHẠT", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 3, "n070": null},

    // ---- ZB03496A (1) ----
    {"fabric": "ZB03496A", "shade": "P193400_03", "color": "黑 MAU DEN", "d060": 15.3, "d070": 7.3, "w060": "中位数", "w070": "中位数", "mtotal": 22.6, "total": 22.6, "rounds": 0.9, "n060": 2, "n070": 2},

    // ---- ZD00486A (2) ----
    {"fabric": "ZD00486A", "shade": "P03J077_02", "color": "黑 MAU DEN", "d060": 2.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 2.2, "total": 2.2, "rounds": 10.8, "n060": 1, "n070": null},
    {"fabric": "ZD00486A", "shade": "P03J905_03", "color": "淺駝LẠC ĐÀ NHẸ", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 2, "n070": null},

    // ---- ZD02284A (2) ----
    {"fabric": "ZD02284A", "shade": "P164809_69", "color": "黑 ĐEN", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZD02284A", "shade": "P208552_02", "color": "欖綠 XANH LÁ CÂY", "d060": 6.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.1, "total": 6.1, "rounds": 3.8, "n060": 1, "n070": null},

    // ---- ZD02295A (2) ----
    {"fabric": "ZD02295A", "shade": "P164809_82", "color": "黑ĐEN", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZD02295A", "shade": "P208553_02", "color": "寶藍MÀU XANH HOÀNG GIA", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": null},

    // ---- ZD02306A (1) ----
    {"fabric": "ZD02306A", "shade": "P164809_69", "color": "黑 ĐEN", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},

    // ---- ZDM0392A (1) ----
    {"fabric": "ZDM0392A", "shade": "C137332_04", "color": "白 MÀU TR?NG", "d060": 4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4, "total": 4, "rounds": 5.9, "n060": 1, "n070": null},

    // ---- ZH00050A (3) ----
    {"fabric": "ZH00050A", "shade": "P193074_01", "color": "黑/MÀU ĐEN", "d060": 8.6, "d070": 8.1, "w060": "P80", "w070": "P80", "mtotal": 15.6, "total": 16.7, "rounds": 1.3, "n060": 80, "n070": 78},
    {"fabric": "ZH00050A", "shade": "P195679_01", "color": "深花灰/ XÁM ĐẬM", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.4, "total": 13.4, "rounds": 1.6, "n060": 37, "n070": null},
    {"fabric": "ZH00050A", "shade": "P195680_01", "color": "宝蓝/NAVY", "d060": 10.4, "d070": 8.5, "w060": "P80", "w070": "P80", "mtotal": 17.9, "total": 18.9, "rounds": 1.1, "n060": 16, "n070": 15},

    // ---- ZH00052A (2) ----
    {"fabric": "ZH00052A", "shade": "P153802_85", "color": "米白/ TRẮNG GẠO", "d060": 8.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.5, "total": 8.7, "rounds": 2.6, "n060": 15, "n070": null},
    {"fabric": "ZH00052A", "shade": "P197403_01", "color": "黑色/ ÐEN", "d060": 6.4, "d070": 9.6, "w060": "P80", "w070": "P80", "mtotal": 15.2, "total": 16, "rounds": 1.4, "n060": 75, "n070": 66},

    // ---- ZH00063A (6) ----
    {"fabric": "ZH00063A", "shade": "P193074_01", "color": "黑/MÀU ĐEN", "d060": 9, "d070": 8.2, "w060": "P80", "w070": "P80", "mtotal": 16.3, "total": 17.2, "rounds": 1.2, "n060": 398, "n070": 376},
    {"fabric": "ZH00063A", "shade": "P193116_01", "color": "米 白/ TRẮNG", "d060": 10.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.6, "total": 10.2, "rounds": 2.2, "n060": 47, "n070": null},
    {"fabric": "ZH00063A", "shade": "P195679_01", "color": "深花灰/ XÁM ĐẬM", "d060": 14.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.5, "total": 14.2, "rounds": 1.5, "n060": 158, "n070": null},
    {"fabric": "ZH00063A", "shade": "P195680_01", "color": "宝蓝/NAVY", "d060": 10.9, "d070": 7.5, "w060": "P80", "w070": "P80", "mtotal": 17.2, "total": 18.4, "rounds": 1.2, "n060": 30, "n070": 29},
    {"fabric": "ZH00063A", "shade": "P203199_01", "color": "深绿/DARK GREEN", "d060": 10.5, "d070": 7.6, "w060": "P80", "w070": "P80", "mtotal": 17.3, "total": 18.1, "rounds": 1.2, "n060": 30, "n070": 29},
    {"fabric": "ZH00063A", "shade": "P203200_01", "color": "酒红/WINE", "d060": 11.4, "d070": 10.1, "w060": "P80", "w070": "P80", "mtotal": 20.9, "total": 21.5, "rounds": 1, "n060": 24, "n070": 16},

    // ---- ZH00064A (3) ----
    {"fabric": "ZH00064A", "shade": "P153802_85", "color": "米白/ TRẮNG GẠO", "d060": 9.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.5, "total": 9.1, "rounds": 2.5, "n060": 27, "n070": null},
    {"fabric": "ZH00064A", "shade": "P197403_01", "color": "黑色/ ÐEN", "d060": 7, "d070": 10.8, "w060": "P80", "w070": "P80", "mtotal": 16.4, "total": 17.8, "rounds": 1.2, "n060": 83, "n070": 76},
    {"fabric": "ZH00064A", "shade": "P203499_01", "color": "浅紫/PURPLE", "d060": 8.1, "d070": 9.9, "w060": "中位数", "w070": "P80", "mtotal": 17.6, "total": 18, "rounds": 1.2, "n060": 7, "n070": 10},

    // ---- ZH00065A (1) ----
    {"fabric": "ZH00065A", "shade": "P201788_06", "color": "麻灰色/DARK GRAY", "d060": 9.3, "d070": 14, "w060": "P80", "w070": "P80", "mtotal": 21.9, "total": 23.3, "rounds": 0.9, "n060": 32, "n070": 29},

    // ---- ZH00081A (3) ----
    {"fabric": "ZH00081A", "shade": "P204997_01", "color": "黑 ĐEN", "d060": 11.4, "d070": 9, "w060": "P80", "w070": "P80", "mtotal": 19.5, "total": 20.4, "rounds": 1, "n060": 46, "n070": 43},
    {"fabric": "ZH00081A", "shade": "P205299_01", "color": "黑色/BLACK", "d060": 11.5, "d070": 6.4, "w060": "中位数", "w070": "中位数", "mtotal": 17.9, "total": 17.9, "rounds": 1.2, "n060": 3, "n070": 3},
    {"fabric": "ZH00081A", "shade": "P205300_01", "color": "花灰/GRAY", "d060": 11.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.8, "total": 11.5, "rounds": 1.9, "n060": 29, "n070": null},

    // ---- ZH00091A (3) ----
    {"fabric": "ZH00091A", "shade": "P193074_01", "color": "黑/MÀU ĐEN", "d060": 8.2, "d070": 7.1, "w060": "中位数", "w070": "中位数", "mtotal": 15.3, "total": 15.3, "rounds": 1.4, "n060": 2, "n070": 1},
    {"fabric": "ZH00091A", "shade": "P193074_02", "color": "黑/MÀU ĐEN", "d060": 10.2, "d070": 7.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.9, "total": 17.9, "rounds": 1.2, "n060": 2, "n070": 2},
    {"fabric": "ZH00091A", "shade": "P195679_03", "color": "深花灰/DARK GRAY", "d060": 12.7, "d070": 8.2, "w060": "中位数", "w070": "中位数", "mtotal": 20.9, "total": 20.9, "rounds": 1, "n060": 5, "n070": 1},

    // ---- ZH00092A (1) ----
    {"fabric": "ZH00092A", "shade": "P204997_02", "color": "黑 ĐEN", "d060": 12.2, "d070": 7.6, "w060": "中位数", "w070": "中位数", "mtotal": 19.8, "total": 19.8, "rounds": 1.1, "n060": 3, "n070": 2},

    // ---- ZHP0026A (3) ----
    {"fabric": "ZHP0026A", "shade": "P04A120_64", "color": "夜寶藍/ NAVY", "d060": 7.2, "d070": 10.6, "w060": "中位数", "w070": "中位数", "mtotal": 17.8, "total": 17.8, "rounds": 1.2, "n060": 9, "n070": 7},
    {"fabric": "ZHP0026A", "shade": "P163986_53", "color": "米白/WHITE", "d060": 7.7, "d070": 7.5, "w060": "P80", "w070": "P80", "mtotal": 14.2, "total": 15.2, "rounds": 1.4, "n060": 12, "n070": 10},
    {"fabric": "ZHP0026A", "shade": "P182262_04", "color": "黑/ÐEN", "d060": 7.3, "d070": 10.1, "w060": "P80", "w070": "P80", "mtotal": 16.3, "total": 17.4, "rounds": 1.2, "n060": 49, "n070": 43},

    // ---- ZHP0041A (4) ----
    {"fabric": "ZHP0041A", "shade": "P164029_43", "color": "米白/TRANG GAO", "d060": 7.5, "d070": 7.2, "w060": "P80", "w070": "P80", "mtotal": 13.4, "total": 14.7, "rounds": 1.5, "n060": 26, "n070": 19},
    {"fabric": "ZHP0041A", "shade": "P172234_02", "color": "灰紅/ PINK", "d060": 7.1, "d070": 9, "w060": "P80", "w070": "P80", "mtotal": 15.1, "total": 16.1, "rounds": 1.3, "n060": 28, "n070": 22},
    {"fabric": "ZHP0041A", "shade": "P182013_07", "color": "黑/MÀU ÐEN", "d060": 6.8, "d070": 10.8, "w060": "P80", "w070": "P80", "mtotal": 16.7, "total": 17.6, "rounds": 1.2, "n060": 156, "n070": 136},
    {"fabric": "ZHP0041A", "shade": "P190117_02", "color": "暗紫蓝/ DARK PURPLE", "d060": 7.1, "d070": 9.8, "w060": "中位数", "w070": "中位数", "mtotal": 16.9, "total": 16.9, "rounds": 1.3, "n060": 5, "n070": 3},

    // ---- ZHP0045A (1) ----
    {"fabric": "ZHP0045A", "shade": "P190890_13", "color": "深花灰/ GRAY", "d060": 8.6, "d070": 12.9, "w060": "P80", "w070": "P80", "mtotal": 21.1, "total": 21.5, "rounds": 1, "n060": 29, "n070": 22},

    // ---- ZHP0051A (1) ----
    {"fabric": "ZHP0051A", "shade": "P190890_14", "color": "深花灰/XÁM", "d060": 9.6, "d070": 13.2, "w060": "P80", "w070": "P80", "mtotal": 21.7, "total": 22.8, "rounds": 0.9, "n060": 18, "n070": 17},

    // ---- ZHP0075A (1) ----
    {"fabric": "ZHP0075A", "shade": "P197477_01", "color": "宝蓝MAU XANH", "d060": 6.7, "d070": 10.8, "w060": "中位数", "w070": "中位数", "mtotal": 17.5, "total": 17.5, "rounds": 1.2, "n060": 2, "n070": 3},

    // ---- ZHP0078A (2) ----
    {"fabric": "ZHP0078A", "shade": "P190484_19", "color": "花灰/MÀU XÁM", "d060": 12, "d070": 8.5, "w060": "中位数", "w070": "中位数", "mtotal": 20.5, "total": 20.5, "rounds": 1, "n060": 3, "n070": 1},
    {"fabric": "ZHP0078A", "shade": "P190890_13", "color": "深花灰/ GRAY", "d060": 6.1, "d070": 12.6, "w060": "中位数", "w070": "中位数", "mtotal": 18.7, "total": 18.7, "rounds": 1.1, "n060": 1, "n070": 1},

    // ---- ZI00531A (5) ----
    {"fabric": "ZI00531A", "shade": "P200206_01", "color": "灰绿 XA´M XANH", "d060": 5.5, "d070": 8.1, "w060": "中位数", "w070": "中位数", "mtotal": 13.6, "total": 13.6, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "ZI00531A", "shade": "P200207_01", "color": "卡其 KAKII", "d060": 4.9, "d070": 9.3, "w060": "中位数", "w070": "中位数", "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "ZI00531A", "shade": "P200312_01", "color": "酒紅 MAU DO", "d060": 6.5, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 15.7, "total": 15.7, "rounds": 1.4, "n060": 1, "n070": 1},
    {"fabric": "ZI00531A", "shade": "P200313_01", "color": "褐色 MAU NAU", "d060": 5.3, "d070": 8.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 1, "n070": 1},
    {"fabric": "ZI00531A", "shade": "P200314_01", "color": "卡其 MAU NAU", "d060": 5.2, "d070": 10.1, "w060": "中位数", "w070": "中位数", "mtotal": 15.3, "total": 15.3, "rounds": 1.4, "n060": 1, "n070": 1},

    // ---- ZI01046A (1) ----
    {"fabric": "ZI01046A", "shade": "P188993_09", "color": "寶藍MÀU XANH HOÀNG GIA", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 1, "n070": null},

    // ---- ZI01343A (1) ----
    {"fabric": "ZI01343A", "shade": "P120857_06", "color": "黑 MAU DEN", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},

    // ---- ZI01444A (1) ----
    {"fabric": "ZI01444A", "shade": "P181443_44", "color": "黑 MAU DEN", "d060": 13.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.6, "total": 13.3, "rounds": 1.7, "n060": 34, "n070": null},

    // ---- ZI01518A (1) ----
    {"fabric": "ZI01518A", "shade": "P147445_01", "color": "黑/ MÀU ĐEN", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- ZI01631A (1) ----
    {"fabric": "ZI01631A", "shade": "P194096_03", "color": "犀牛灰 MAU XAM", "d060": 13.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 1, "n070": null},

    // ---- ZI01667A (1) ----
    {"fabric": "ZI01667A", "shade": "P198050_01", "color": "黑色 MAU DEN", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 2, "n070": null},

    // ---- ZI02045A (1) ----
    {"fabric": "ZI02045A", "shade": "P164809_04", "color": "黑/MÀU ĐEN", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 1, "n070": null},

    // ---- ZI02127A (1) ----
    {"fabric": "ZI02127A", "shade": "P164809_04", "color": "黑/MÀU ĐEN", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 1, "n070": null},

    // ---- ZIM0406A (1) ----
    {"fabric": "ZIM0406A", "shade": "P171996_10", "color": "肉杏 MAU MO", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},

    // ---- ZJ00628A (1) ----
    {"fabric": "ZJ00628A", "shade": "C01B736_39", "color": "白 MAU  TRANG", "d060": 4.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.1, "total": 4.1, "rounds": 5.7, "n060": 1, "n070": null},

    // ---- ZJ00709A (16) ----
    {"fabric": "ZJ00709A", "shade": "P00F464_03", "color": "深灰XÁM ĐẬM", "d060": 13.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P103107_15", "color": "煙灰TRO", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 3, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P107355_05", "color": "黑/MÀU ĐEN", "d060": 12.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 2, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P107355_06", "color": "黑ĐEN", "d060": 16, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16, "total": 16, "rounds": 1.4, "n060": 2, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P123222_08", "color": "寶藍ĐÁ SAPPHIRE", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P123222_13", "color": "寶藍XANH DƯƠNG", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P132116_02", "color": "深藍MÀU XANH ĐẬM", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P132117_04", "color": "寶藍MÀU XANH HOÀNG GIA", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 2, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P132118_04", "color": "灰藍XÁM XANH", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P132119_02", "color": "深紅ĐỎ ĐẬM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P132119_04", "color": "深紅 ĐỎ THẪM", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P132123_04", "color": "彩藍MÀU XANH ĐẦY MÀU SẮC", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P148672_02", "color": "海藍MÀU XANH BIỂN", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 3, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P165000_07", "color": "淺灰XÁM NHẠT", "d060": 14.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P173722_02", "color": "雀藍XANH LAM", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ00709A", "shade": "P189813_02", "color": "中灰 MÀU XÁM", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 2, "n070": null},

    // ---- ZJ01021A (2) ----
    {"fabric": "ZJ01021A", "shade": "P03C587_01", "color": "黑 MAU DEN", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "ZJ01021A", "shade": "P190135_02", "color": "黑 MÀU ĐEN", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},

    // ---- ZJ01093A (1) ----
    {"fabric": "ZJ01093A", "shade": "P179452_01", "color": "石杏ĐÁ MƠ", "d060": 13.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.9, "total": 13.9, "rounds": 1.6, "n060": 1, "n070": null},

    // ---- ZJ01160A (3) ----
    {"fabric": "ZJ01160A", "shade": "C108088_64", "color": "漂白/TRẮNG", "d060": 5.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 5.1, "total": 5.8, "rounds": 4, "n060": 31, "n070": null},
    {"fabric": "ZJ01160A", "shade": "P102168_53", "color": "卡其 MÀU KAKI", "d060": 5.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.5, "total": 5.5, "rounds": 4.2, "n060": 3, "n070": null},
    {"fabric": "ZJ01160A", "shade": "P206325_05", "color": "黑 MÀU DEN", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},

    // ---- ZJ01420A (1) ----
    {"fabric": "ZJ01420A", "shade": "P147436_93", "color": "黑 MAU DEN", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 1, "n070": null},

    // ---- ZJ01587A (6) ----
    {"fabric": "ZJ01587A", "shade": "C108088_80", "color": "白 MAU TRANG", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "ZJ01587A", "shade": "C137345_76", "color": "白 TRẮNG", "d060": 5.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.2, "total": 5.2, "rounds": 4.5, "n060": 1, "n070": null},
    {"fabric": "ZJ01587A", "shade": "P116100_17", "color": "肉色MÀU DA", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZJ01587A", "shade": "P137576_14", "color": "深玫紅  ĐỎ HỒNG ĐẬM", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJ01587A", "shade": "P147436_11", "color": "黑 MAU DEN", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ01587A", "shade": "P206325_04", "color": "黑 ĐEN", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 4, "n070": null},

    // ---- ZJ02753A (2) ----
    {"fabric": "ZJ02753A", "shade": "C108088_18", "color": "白 MAU TRANG", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},
    {"fabric": "ZJ02753A", "shade": "P03Z704_13", "color": "黑 MAU DEN", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},

    // ---- ZJ03195A (1) ----
    {"fabric": "ZJ03195A", "shade": "C137069_01", "color": "白 MAU TRANG", "d060": 4.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.4, "total": 4.4, "rounds": 5.3, "n060": 1, "n070": null},

    // ---- ZJ03977A (1) ----
    {"fabric": "ZJ03977A", "shade": "P00U636_02", "color": "杏肉色 MA`U MO", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},

    // ---- ZJ04786A (2) ----
    {"fabric": "ZJ04786A", "shade": "C189283_06", "color": "漂白  THUỐC TẨY", "d060": 5.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.9, "total": 5.9, "rounds": 3.9, "n060": 1, "n070": null},
    {"fabric": "ZJ04786A", "shade": "P194683_01", "color": "大红MÀU ĐỎ", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- ZJ04978A (1) ----
    {"fabric": "ZJ04978A", "shade": "P02Z812_01", "color": "寶藍, XANH NH?T", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- ZJ05978A (6) ----
    {"fabric": "ZJ05978A", "shade": "P101819_13", "color": "珊瑚橙CAM SAN HÔ", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ05978A", "shade": "P160183_04", "color": "粉紅HỒNG", "d060": 5.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.8, "total": 5.8, "rounds": 4, "n060": 1, "n070": null},
    {"fabric": "ZJ05978A", "shade": "P161822_01", "color": "翠湖綠HỒ EMERALD XANH", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "ZJ05978A", "shade": "P170726_03", "color": "杏肉色 MÀU MƠ", "d060": 13.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 4, "n070": null},
    {"fabric": "ZJ05978A", "shade": "P173959_06", "color": "蝦紅TÔM ĐỎ", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJ05978A", "shade": "P177083_07", "color": "淺紫灰XÁM PHỚT TÍM NHẠT", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},

    // ---- ZJ06667A (1) ----
    {"fabric": "ZJ06667A", "shade": "C108088_27", "color": "漂白", "d060": 8.7, "d070": 3.5, "w060": "中位数", "w070": "中位数", "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 2, "n070": 1},

    // ---- ZJ07381A (2) ----
    {"fabric": "ZJ07381A", "shade": "P100071_40", "color": "卡其MÀU KAKI", "d060": 6.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.5, "total": 6.5, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "ZJ07381A", "shade": "P147436_17", "color": "黑ĐEN", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 1, "n070": null},

    // ---- ZJ08743A (4) ----
    {"fabric": "ZJ08743A", "shade": "C137345_30", "color": "漂白/TRẮNG", "d060": 8.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 6.4, "total": 8.4, "rounds": 2.7, "n060": 11, "n070": null},
    {"fabric": "ZJ08743A", "shade": "P100075_09", "color": "黑/MÀU ĐEN", "d060": 9.9, "d070": 11.2, "w060": "P80", "w070": "P80", "mtotal": 19.4, "total": 21.1, "rounds": 1, "n060": 14, "n070": 14},
    {"fabric": "ZJ08743A", "shade": "P103047_30", "color": "桃肉THỊT ĐÀO", "d060": 15.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.5, "total": 15.2, "rounds": 1.4, "n060": 14, "n070": null},
    {"fabric": "ZJ08743A", "shade": "P109283_26", "color": "淺灰MÀU XÁM NHẠT", "d060": 14.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.9, "total": 14.7, "rounds": 1.5, "n060": 17, "n070": null},

    // ---- ZJ09398A (1) ----
    {"fabric": "ZJ09398A", "shade": "C130513_46", "color": "白TRẮNG", "d060": 5.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.1, "total": 5.1, "rounds": 4.6, "n060": 3, "n070": null},

    // ---- ZJ10762A (1) ----
    {"fabric": "ZJ10762A", "shade": "P135503_32", "color": "黑 MÀU ĐEN", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},

    // ---- ZJ10986A (26) ----
    {"fabric": "ZJ10986A", "shade": "C111645_55", "color": "白TRẮNG", "d060": 6.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 5.9, "total": 6.7, "rounds": 3.4, "n060": 17, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P130271_01", "color": "深紅ĐỎ ĐẬM", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 8, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P135464_25", "color": "淺灰XÁM NHẠT", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 7, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P135485_09", "color": "深藍", "d060": 10.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.7, "total": 10.5, "rounds": 2.1, "n060": 143, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P135485_24", "color": "深藍/XANH NAVY", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 8, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P135503_29", "color": "黑/MÀU ĐEN", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P138726_01", "color": "寶藍ĐÁ SAPPHIRE", "d060": 11.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.8, "total": 11.7, "rounds": 1.9, "n060": 52, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P153477_03", "color": "卡其KAKI", "d060": 10.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.4, "total": 10.1, "rounds": 2.2, "n060": 31, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P161123_07", "color": "暗藍 XANH LAM ĐẬM", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P162188_15", "color": "鮮紅MÀU ĐỎ TƯƠI", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 8, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P180641_03", "color": "磚紅ĐỎ GẠCH", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P180641_04", "color": "磚紅ĐỎ GẠCH", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P184233_02", "color": "紫紅 ĐỎ TÍM", "d060": 10.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.1, "total": 10.9, "rounds": 2.1, "n060": 18, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P189773_03", "color": "欖綠", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P195366_06", "color": "卡其啡 NÂU KAKI", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P195367_06", "color": "暗綠MÀU XANH ĐẬM", "d060": 13.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 2, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P197077_04", "color": "黑ĐEN", "d060": 11.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.1, "total": 11.8, "rounds": 1.9, "n060": 288, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P197077_18", "color": "黑ĐEN", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 4, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P197077_19", "color": "黑ĐEN", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P200715_03", "color": "木啡NÂU GỖ", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 4, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P200715_04", "color": "木啡NÂU GỖ", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 5, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P207953_03", "color": "鮮紅ĐỎ RỰC", "d060": 14, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 4, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P210142_01", "color": "卡其啡 MÀU KAKII", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P210180_02", "color": "於紅 MÀU H?NG", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P210211_01", "color": "黑ĐEN", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ10986A", "shade": "P210212_01", "color": "灰藍XÁM XANH", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},

    // ---- ZJ11858A (1) ----
    {"fabric": "ZJ11858A", "shade": "C112171_02", "color": "漂白/TRẮNG", "d060": 3.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 3.9, "total": 3.9, "rounds": 6, "n060": 1, "n070": null},

    // ---- ZJ11938A (2) ----
    {"fabric": "ZJ11938A", "shade": "C111822_20", "color": "白 TRẮNG", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},
    {"fabric": "ZJ11938A", "shade": "P187353_06", "color": "黑 MAU DEN", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 2, "n070": null},

    // ---- ZJ12047G (1) ----
    {"fabric": "ZJ12047G", "shade": "C137691_34", "color": "白", "d060": 4.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.8, "total": 4.8, "rounds": 4.9, "n060": 2, "n070": null},

    // ---- ZJ12070A (20) ----
    {"fabric": "ZJ12070A", "shade": "C137711_09", "color": "白 MÀU TRẮNG", "d060": 7.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 6.2, "total": 7.3, "rounds": 3.1, "n060": 21, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P120463_13", "color": "黑ĐEN", "d060": 10, "d070": null, "w060": "P80", "w070": null, "mtotal": 9, "total": 10, "rounds": 2.3, "n060": 76, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P123113_15", "color": "寶藍ĐÁ SAPPHIRE", "d060": 10.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.1, "total": 10.6, "rounds": 2.1, "n060": 41, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P154979_03", "color": "淺藍 XANH NHẠT", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P157333_04", "color": "深草綠 MÀU XANH LÁ CÂY ĐẬM", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P168463_02", "color": "大紅MÀU ĐỎ TƯƠI", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P168467_05", "color": "巧克力 SÔCÔLA", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 3, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182487_01", "color": "深湖綠HỒ XANH SÂU", "d060": 15.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182488_01", "color": "欖綠XANH Ô LIU", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 7, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182491_04", "color": "紫藍 TÍM XANH", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182494_01", "color": "酒紅RƯỢU VANG ĐỎ", "d060": 15.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 5, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182497_01", "color": "深綠 MÀU XANH ĐẬM", "d060": 15.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.6, "total": 15.6, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182498_01", "color": "天藍 MÀU XANH DA TRỜI", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182499_01", "color": "中藍 XANH LAM TRUNG BÌNH", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182503_01", "color": "暗粉紅 MÀU HỒNG ĐẬM", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182505_01", "color": "蕉黃 MÀU VÀNG CHUỐI", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182508_01", "color": "彩藍 XANH LAM NHẠT", "d060": 15.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182509_01", "color": "鮮紅 MÀU ĐỎ TƯƠI", "d060": 16, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16, "total": 16, "rounds": 1.4, "n060": 2, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182510_01", "color": "暗蔚藍 XANH ĐẬM", "d060": 14.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.5, "total": 14.5, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZJ12070A", "shade": "P182641_04", "color": "酒紫紅RƯỢU VANG TÍM", "d060": 10.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.7, "total": 10.3, "rounds": 2.2, "n060": 11, "n070": null},

    // ---- ZJ12231A (1) ----
    {"fabric": "ZJ12231A", "shade": "P128165_03", "color": "霧粉紅 HỒNG PHẤN", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 1, "n070": null},

    // ---- ZJ13096A (31) ----
    {"fabric": "ZJ13096A", "shade": "C137345_33", "color": "白", "d060": 6.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 4.9, "total": 6.1, "rounds": 3.8, "n060": 11, "n070": null},
    {"fabric": "ZJ13096A", "shade": "C137345_39", "color": "白", "d060": 5.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.5, "total": 5.5, "rounds": 4.2, "n060": 5, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P100071_51", "color": "卡其", "d060": 11.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.9, "total": 11.5, "rounds": 1.9, "n060": 15, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P100071_80", "color": "卡其MÀU KAKI", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 6, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P103047_31", "color": "桃肉", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 9, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P103135_31", "color": "灰紫", "d060": 11.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.9, "total": 11.9, "rounds": 1.9, "n060": 6, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P103135_42", "color": "灰紫 MÀU TÍM NH?T", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 7, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P104629_43", "color": "米白 MAU TRANG", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 3, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P112991_14", "color": "蝦紅", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P112991_15", "color": "蝦紅TÔM ĐỎ", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 3, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P121148_78", "color": "卡其MÀU KAKI", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 8, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P132099_08", "color": "薄荷藍 XANH BẠC HÀ", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 3, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P137946_16", "color": "褐灰紅NÂU-XÁM-ĐỎ", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P147436_61", "color": "黑", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 5, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P147436_61", "color": "黑MÀU ĐEN", "d060": 10.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.2, "total": 10.2, "rounds": 2.2, "n060": 12, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P147436_99", "color": "黑 MÀU DEN", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 3, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P149924_05", "color": "灰紅ĐỎ XÁM", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P153162_19", "color": "酒紫 MÀU TÍM RƯỢU VANG", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P153162_21", "color": "酒紫 TÍM RƯỢU VANG", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P174892_02", "color": "粉紫MÀU TÍM HỒNG", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P175201_06", "color": "灰紫紅MÀU ĐỎ TÍM XÁM", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P179384_03", "color": "淡紫紅MÀU TÍM ĐỎ NHẠT", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 3, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P179389_12", "color": "深紅ĐỎ THẪM", "d060": 15, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15, "total": 15, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P179450_01", "color": "淺灰藍XÁM NHẠT XANH LAM", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 8, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P183551_03", "color": "灰藍 MAU XANH", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P189635_01", "color": "灰紫藍 XÁM TÍM", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P198317_04", "color": "暗雀藍XANH ĐẬM", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P198318_04", "color": "淺灰XÁM NHẠT", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P199307_03", "color": "灰紫紅 ĐỎ TÍM XÁM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P202731_04", "color": "淡藍MÀU XANH NHẠT", "d060": 6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6, "total": 6, "rounds": 3.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13096A", "shade": "P212126_01", "color": "淺黃MÀU VÀNG NHẠT", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},

    // ---- ZJ13142A (1) ----
    {"fabric": "ZJ13142A", "shade": "P207209_01", "color": "淡米白MÀU TR?NG NGÀ", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- ZJ13182A (2) ----
    {"fabric": "ZJ13182A", "shade": "P138726_01", "color": "寶藍ĐÁ SAPPHIRE", "d060": 12.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.1, "total": 12.7, "rounds": 1.7, "n060": 22, "n070": null},
    {"fabric": "ZJ13182A", "shade": "P153477_03", "color": "卡其KAKI", "d060": 10.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.5, "total": 10.1, "rounds": 2.2, "n060": 17, "n070": null},

    // ---- ZJ13461A (15) ----
    {"fabric": "ZJ13461A", "shade": "P173674_01", "color": "LB煙灰藍/WW白", "d060": 9.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.1, "total": 9.7, "rounds": 2.3, "n060": 12, "n070": null},
    {"fabric": "ZJ13461A", "shade": "P177270_01", "color": "KK黑/ME煙灰 KK ĐEN/ME XÁM KHÓI", "d060": 5, "d070": 11.8, "w060": "P80", "w070": "P80", "mtotal": 14.9, "total": 16.8, "rounds": 1.3, "n060": 29, "n070": 20},
    {"fabric": "ZJ13461A", "shade": "P186304_01", "color": "WW白/ME煙灰", "d060": 8.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.1, "total": 8.7, "rounds": 2.6, "n060": 13, "n070": null},
    {"fabric": "ZJ13461A", "shade": "P186304_01", "color": "WW白/ME煙灰 MAU GHI NHAT", "d060": 9.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.2, "total": 9.9, "rounds": 2.3, "n060": 195, "n070": null},
    {"fabric": "ZJ13461A", "shade": "P197077_06", "color": "黑 MAU DEN", "d060": 8.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.2, "total": 8.3, "rounds": 2.7, "n060": 34, "n070": null},
    {"fabric": "ZJ13461A", "shade": "P199290_01", "color": "DN深啡/DN深啡 NÂU SẪM", "d060": 6.2, "d070": 12, "w060": "中位数", "w070": "中位数", "mtotal": 18.2, "total": 18.2, "rounds": 1.2, "n060": 5, "n070": 5},
    {"fabric": "ZJ13461A", "shade": "P200901_01", "color": "MN木啡/MN木啡 NÂU GỖ MN/NÂU GỖ MN", "d060": 6.5, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 16.2, "total": 16.2, "rounds": 1.3, "n060": 2, "n070": 3},
    {"fabric": "ZJ13461A", "shade": "P200902_01", "color": "MB灰藍/LB灰藍 XANH XÁM MB/XANH XÁM", "d060": 8.5, "d070": 11, "w060": "中位数", "w070": "中位数", "mtotal": 19.5, "total": 19.5, "rounds": 1.1, "n060": 3, "n070": 3},
    {"fabric": "ZJ13461A", "shade": "P200903_01", "color": "DG欖綠/MG枯欖綠 XANH Ô LIU DG/XANH", "d060": 6.5, "d070": 10.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.2, "total": 17.2, "rounds": 1.2, "n060": 7, "n070": 7},
    {"fabric": "ZJ13461A", "shade": "P200904_01", "color": "LB灰藍/LB淺水藍 XANH XÁM LB/XANH NG", "d060": 8.7, "d070": 7.8, "w060": "P80", "w070": "P80", "mtotal": 15.5, "total": 16.5, "rounds": 1.3, "n060": 21, "n070": 13},
    {"fabric": "ZJ13461A", "shade": "P200905_01", "color": "WW白/LB淺藍 MAU TRANG", "d060": 9, "d070": 6.4, "w060": "中位数", "w070": "中位数", "mtotal": 15.4, "total": 15.4, "rounds": 1.4, "n060": 4, "n070": 1},
    {"fabric": "ZJ13461A", "shade": "P200912_01", "color": "DN酒紫啡/XR酒紫紅TÍM RƯỢU VANG NÂU D", "d060": 6.5, "d070": 11.7, "w060": "中位数", "w070": "中位数", "mtotal": 18.2, "total": 18.2, "rounds": 1.2, "n060": 6, "n070": 7},
    {"fabric": "ZJ13461A", "shade": "P205295_01", "color": "LB灰藍/LB淺藍LB XÁM-XANH / LB XANH", "d060": 6.3, "d070": 6, "w060": "P80", "w070": "中位数", "mtotal": 12.2, "total": 12.3, "rounds": 1.8, "n060": 13, "n070": 8},
    {"fabric": "ZJ13461A", "shade": "P210357_01", "color": "DR酒紅/DR暗紅DR ĐỎ TÍA/DR ĐỎ SẪM", "d060": 6, "d070": 10.3, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 3, "n070": 3},
    {"fabric": "ZJ13461A", "shade": "P210367_01", "color": "DG深綠/MG草綠 DG XANH LÁ ĐẬM / MG", "d060": 6.3, "d070": 10.4, "w060": "中位数", "w070": "中位数", "mtotal": 16.7, "total": 16.7, "rounds": 1.3, "n060": 4, "n070": 5},

    // ---- ZJ13532A (25) ----
    {"fabric": "ZJ13532A", "shade": "C189391_01", "color": "白 MAU TRANG", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P197081_04", "color": "磚紅 — ĐỎ GẠCH", "d060": 13.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.6, "total": 13.6, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P197083_03", "color": "淺藍MÀU XANH NHẠT", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P197605_01", "color": "宝蓝ĐÁ SAPPHIRE", "d060": 18.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 18.2, "total": 18.2, "rounds": 1.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P197607_01", "color": "淺灰綠XÁM NHẠT", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P198356_05", "color": "黑ĐEN", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 7, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199449_01", "color": "葉綠DIỆP LỤC", "d060": 14.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.4, "total": 14.4, "rounds": 1.5, "n060": 3, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199450_01", "color": "橙紅MÀU ĐỎ CAM", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 3, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199451_01", "color": "灰紅XÁM ĐỎ", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199452_01", "color": "中藍XANH LAM TRUNG BÌNH", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199453_01", "color": "枯欖綠XANH Ô LIU HÉO", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199454_01", "color": "深蓝MÀU XANH ĐẬM", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199456_01", "color": "鮮紅MÀU ĐỎ TƯƠI", "d060": 16.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.6, "total": 16.6, "rounds": 1.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P199458_01", "color": "深紅ĐỎ ĐẬM", "d060": 15.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 2, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P202428_03", "color": "中彩藍 — XANH LAM TRUNG BÌNH", "d060": 14, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P202430_01", "color": "深枚紅 — ĐỎ HỒNG ĐẬM", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P202435_02", "color": "橙紅 — ĐỎ CAM", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P202437_01", "color": "彩藍 — XANH LAM TƯƠI", "d060": 21, "d070": null, "w060": "中位数", "w070": null, "mtotal": 21, "total": 21, "rounds": 1, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P202438_02", "color": "天藍 — XANH DA TRỜI", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P204017_01", "color": "雀藍 — XANH CÔNG (PEACOCK BLUE", "d060": 15, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15, "total": 15, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P204018_01", "color": "湖绿 — XANH HỒ / XANH NGỌC NHẠT", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P204019_01", "color": "寶藍 — XANH SAPPHIRE / XANH HOÀN", "d060": 13.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 3, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P204021_01", "color": "深绿 — XANH LÁ ĐẬM", "d060": 15.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P204022_01", "color": "紫枚紅 — ĐỎ HỒNG TÍM", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJ13532A", "shade": "P204023_01", "color": "彩藍 — XANH LAM TƯƠI", "d060": 14.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 1, "n070": null},

    // ---- ZJ13554A (30) ----
    {"fabric": "ZJ13554A", "shade": "C137588_01", "color": "白/TRẮNG", "d060": 9, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.7, "total": 9, "rounds": 2.5, "n060": 48, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177004_01", "color": "黑色/ MÀU ĐEN", "d060": 8.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 8, "total": 8.8, "rounds": 2.6, "n060": 69, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177120_01", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 9.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.1, "total": 9.7, "rounds": 2.3, "n060": 23, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177121_01", "color": "藍色MÀU XANH DA TRỜI", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 3, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177122_01", "color": "深藍", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 4, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177123_01", "color": "薄荷綠XANH BẠC HÀ", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177131_02", "color": "酒紫紅RƯỢU TÍM", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 3, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177132_01", "color": "湖藍HỒ XANH", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177133_01", "color": "灰紅XÁM ĐỎ", "d060": 11.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.6, "total": 11.7, "rounds": 1.9, "n060": 11, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177134_02", "color": "淺紫/ MAUTIM", "d060": 10.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.8, "total": 10.3, "rounds": 2.2, "n060": 10, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177135_01", "color": "大紅MÀU ĐỎ", "d060": 11, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.3, "total": 11, "rounds": 2, "n060": 10, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177136_01", "color": "杏卡其MÀU KHAKI MƠ", "d060": 10.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.3, "total": 10.9, "rounds": 2.1, "n060": 10, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P177871_01", "color": "湖水藍HỒ XANH", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 4, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P178198_01", "color": "浅蓝", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 7, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P178354_01", "color": "天藍MÀU XANH DA TRỜI", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 3, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P179999_01", "color": "淺綠", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P180164_01", "color": "粉紅  MAU HONG", "d060": 6.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.9, "total": 6.9, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P180477_01", "color": "灰紅", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P181493_01", "color": "淺紫MÀU TÍM NHẠT", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 7, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P183109_01", "color": "灰紅ĐỎ XÁM", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P183110_01", "color": "粉紅", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P186706_02", "color": "淺灰藍 MÀU XÁM XANH NHẠT", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P189525_01", "color": "灰藍XÁM XANH", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P189526_01", "color": "暗紫紅", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 3, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P189628_01", "color": "枯绿XANH HÉO", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P194742_01", "color": "榄绿 XANH OLIVE", "d060": 11.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.8, "total": 11.1, "rounds": 2, "n060": 11, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P195863_01", "color": "浅灰蓝 MÀU XANH DƯƠNG NHẠT", "d060": 9.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.4, "total": 9.3, "rounds": 2.4, "n060": 13, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P196757_01", "color": "淺灰藍XANH XÁM NHẠT", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 2, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P196843_01", "color": "暗紫MÀU TÍM ĐẬM", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 3, "n070": null},
    {"fabric": "ZJ13554A", "shade": "P196851_01", "color": "暗紫MÀU TÍM ĐẬM", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 3, "n070": null},

    // ---- ZJ13555A (39) ----
    {"fabric": "ZJ13555A", "shade": "C137588_01", "color": "白/TRẮNG", "d060": 11.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.1, "total": 11.4, "rounds": 2, "n060": 35, "n070": null},
    {"fabric": "ZJ13555A", "shade": "C137589_04", "color": "白/TRẮNG", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 8, "n070": null},
    {"fabric": "ZJ13555A", "shade": "C189629_01", "color": "白 TRẮNG", "d060": 6.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.2, "total": 6.2, "rounds": 3.7, "n060": 2, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P113667_02", "color": "深綠/ XANH ĐẬM", "d060": 8.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.5, "total": 8.5, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P162893_03", "color": "玉米黃MÀU VÀNG", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177004_01", "color": "黑色/ MÀU ĐEN", "d060": 8.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.1, "total": 8.7, "rounds": 2.6, "n060": 50, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177120_01", "color": "淺粉紅MÀU HỒNG NHẠT", "d060": 9.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.8, "total": 9.5, "rounds": 2.4, "n060": 16, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177121_01", "color": "藍色MÀU XANH DA TRỜI", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177125_03", "color": "黑/MÀU ĐEN", "d060": 7.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.2, "total": 7.5, "rounds": 3.1, "n060": 10, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177128_01", "color": "欖綠XANH Ô LIU", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177130_03", "color": "桃肉THỊT ĐÀO", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 3, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177131_02", "color": "酒紫紅RƯỢU TÍM", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 6, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177133_01", "color": "灰紅XÁM ĐỎ", "d060": 11.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.2, "total": 11.7, "rounds": 1.9, "n060": 17, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177134_02", "color": "淺紫/ MAUTIM", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 8, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P177136_01", "color": "杏卡其MÀU KHAKI MƠ", "d060": 11.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.5, "total": 11.5, "rounds": 1.9, "n060": 32, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P180164_01", "color": "粉紅  MAU HONG", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 9, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P180477_01", "color": "灰紅", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 3, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P180477_02", "color": "灰紅XÁM ĐỎ", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P183109_01", "color": "灰紅ĐỎ XÁM", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P189524_01", "color": "暗紫藍", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 3, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P189526_01", "color": "暗紫紅", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 7, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P191163_01", "color": "浅蓝", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 3, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P194742_01", "color": "榄绿 XANH OLIVE", "d060": 10.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.3, "total": 10.6, "rounds": 2.1, "n060": 13, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P195863_01", "color": "浅灰蓝 MÀU XANH DƯƠNG NHẠT", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 2, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P196843_01", "color": "暗紫MÀU TÍM ĐẬM", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P196851_01", "color": "暗紫MÀU TÍM ĐẬM", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 3, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P198012_02", "color": "深紅 MAU DO", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P198463_02", "color": "啡卡其/ NÂU KAKI", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P199015_01", "color": "寶藍XANH HOÀNG GIA", "d060": 14.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 2, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P202279_01", "color": "粉紅 MÀU HỒNG", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P202328_01", "color": "紫藍TÍM XANH", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P203057_01", "color": "水蓝MÀU XANH NƯỚC BIỂN", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P205524_01", "color": "紫紅 MÀU ĐỎ TÍM", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P205987_01", "color": "水綠 MÀU XANH", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P206027_01", "color": "杏色 MÀU MƠ", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P206028_01", "color": "浅蓝MÀU XANH NHẠT", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P206035_01", "color": "深灰蓝XÁM XANH ĐẬM", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 3, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P208217_01", "color": "深红/ ĐỎ THẪM", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZJ13555A", "shade": "P208639_01", "color": "灰紫紅 TÍM ĐỎ XÁM", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 2, "n070": null},

    // ---- ZJ13566A (19) ----
    {"fabric": "ZJ13566A", "shade": "C137588_04", "color": "白TRẮNG", "d060": 8.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 6, "total": 8.1, "rounds": 2.8, "n060": 10, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P177004_05", "color": "黑 MÀU ĐEN", "d060": 9.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.6, "total": 9.3, "rounds": 2.4, "n060": 11, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P180477_02", "color": "灰紅XÁM ĐỎ", "d060": 11.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.6, "total": 11.2, "rounds": 2, "n060": 10, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P189526_02", "color": "暗紫紅MÀU TÍM ĐẬM", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P196757_02", "color": "淺灰藍 MÀU XÁM XANH", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 4, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P198199_01", "color": "灰卡其 MÀU KAKI XÁM", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P198486_01", "color": "暗紫紅MÀU ĐỎ TÍM SẪM", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P199015_02", "color": "寶藍 XANH HOÀNG GIA", "d060": 14, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14, "total": 14, "rounds": 1.6, "n060": 5, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P205985_04", "color": "深紫/ MÀU TÍM ĐẬM", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 4, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P205988_02", "color": "淺粉紅/ HỒNG NHẠT", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P206657_02", "color": "米白/MÀU TRẮNG NGÀ", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P208111_01", "color": "淺褐 NÂU NHẠT / NÂU BE", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P208112_01", "color": "暗紫紅 ĐỎ TÍM ĐẬM", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P208113_01", "color": "粉紅 HỒNG", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P208642_02", "color": "淺灰紫MÀU TÍM XÁM NHẠT", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P211041_02", "color": "淺黃 VÀNG NHẠT", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P211055_01", "color": "水藍 XANH NGỌC", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P211431_02", "color": "粉紅 HỒNG", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ13566A", "shade": "P211613_01", "color": "浅粉綠XANH LỤC PHỚT", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 1, "n070": null},

    // ---- ZJ13645A (2) ----
    {"fabric": "ZJ13645A", "shade": "P179325_02", "color": "花灰彩蓝/XANH XÁM", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 6, "n070": null},
    {"fabric": "ZJ13645A", "shade": "P199015_04", "color": "寶藍XANH HOÀNG GIA", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},

    // ---- ZJ13646A (2) ----
    {"fabric": "ZJ13646A", "shade": "P177192_01", "color": "萤光橙 MÀU CAM HUỲNH QUANG", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ13646A", "shade": "P179325_02", "color": "花灰彩蓝/XANH XÁM", "d060": 9.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.1, "total": 9.8, "rounds": 2.3, "n060": 21, "n070": null},

    // ---- ZJ13764A (1) ----
    {"fabric": "ZJ13764A", "shade": "C189318_01", "color": "白 MAU TRANG", "d060": 4.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.9, "total": 4.9, "rounds": 4.7, "n060": 2, "n070": null},

    // ---- ZJ13973A (1) ----
    {"fabric": "ZJ13973A", "shade": "P162428_48", "color": "黑/MÀU ĐEN", "d060": 7.1, "d070": 7.6, "w060": "中位数", "w070": "中位数", "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 1, "n070": 1},

    // ---- ZJ13982A (1) ----
    {"fabric": "ZJ13982A", "shade": "P124527_43", "color": "黑 MÀU ĐEN", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},

    // ---- ZJ13992A (5) ----
    {"fabric": "ZJ13992A", "shade": "P182806_01", "color": "黑色 MÀU ĐEN", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 7, "n070": null},
    {"fabric": "ZJ13992A", "shade": "P198505_01", "color": "寶藍 MÀU XANH", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 5, "n070": null},
    {"fabric": "ZJ13992A", "shade": "P198506_01", "color": "米白 MÀU TRẮNG", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 7, "n070": null},
    {"fabric": "ZJ13992A", "shade": "P198507_01", "color": "卡其 MÀU DA", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 5, "n070": null},
    {"fabric": "ZJ13992A", "shade": "P198508_01", "color": "橙紅 MÀU ĐỎ", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 3, "n070": null},

    // ---- ZJ14053A (2) ----
    {"fabric": "ZJ14053A", "shade": "P185861_04", "color": "寶藍ĐÁ SAPPHIRE", "d060": 12.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 12.7, "rounds": 1.7, "n060": 26, "n070": null},
    {"fabric": "ZJ14053A", "shade": "P197077_02", "color": "黑ĐEN", "d060": 13.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.6, "total": 13.3, "rounds": 1.7, "n060": 17, "n070": null},

    // ---- ZJ14133A (2) ----
    {"fabric": "ZJ14133A", "shade": "C111822_17", "color": "白 MAU TRANG", "d060": 5.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.3, "total": 5.3, "rounds": 4.4, "n060": 7, "n070": null},
    {"fabric": "ZJ14133A", "shade": "P142670_07", "color": "黑 MAU DEN", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 6, "n070": null},

    // ---- ZJ14148A (1) ----
    {"fabric": "ZJ14148A", "shade": "P164809_32", "color": "黑/MÀU ĐEN", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},

    // ---- ZJ14150A (1) ----
    {"fabric": "ZJ14150A", "shade": "P103652_62", "color": "花灰蓝/XANH XÁM", "d060": 6.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.9, "total": 6.9, "rounds": 3.3, "n060": 1, "n070": null},

    // ---- ZJ14224A (3) ----
    {"fabric": "ZJ14224A", "shade": "C137396_02", "color": "漂白/TRẮNG", "d060": 8.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.8, "total": 8.3, "rounds": 2.7, "n060": 21, "n070": null},
    {"fabric": "ZJ14224A", "shade": "P164808_15", "color": "寶藍/MÀU XANH NGỌC BÍCH", "d060": 11.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.8, "total": 11.4, "rounds": 2, "n060": 15, "n070": null},
    {"fabric": "ZJ14224A", "shade": "P164809_04", "color": "黑/MÀU ĐEN", "d060": 11.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.4, "total": 11.8, "rounds": 1.9, "n060": 91, "n070": null},

    // ---- ZJ14239A (2) ----
    {"fabric": "ZJ14239A", "shade": "P04A345_81", "color": "深灰/MÀU XÁM ĐẬM", "d060": 8.2, "d070": 10.8, "w060": "中位数", "w070": "中位数", "mtotal": 19, "total": 19, "rounds": 1.1, "n060": 5, "n070": 3},
    {"fabric": "ZJ14239A", "shade": "P103652_56", "color": "花灰藍/XANH XÁM", "d060": 11.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 11, "total": 11.1, "rounds": 2, "n060": 11, "n070": null},

    // ---- ZJ14299A (15) ----
    {"fabric": "ZJ14299A", "shade": "P193817_01", "color": "卡其/BEIGE", "d060": 14.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 14.2, "total": 14.5, "rounds": 1.5, "n060": 18, "n070": null},
    {"fabric": "ZJ14299A", "shade": "P193818_01", "color": "酒红/RƯỢU VANG", "d060": 12.5, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 22, "total": 22, "rounds": 0.9, "n060": 3, "n070": 3},
    {"fabric": "ZJ14299A", "shade": "P193819_01", "color": "藏蓝/NAVY", "d060": 12.8, "d070": 9.8, "w060": "P80", "w070": "P80", "mtotal": 21.5, "total": 22.6, "rounds": 0.9, "n060": 31, "n070": 24},
    {"fabric": "ZJ14299A", "shade": "P193820_01", "color": "中灰/XÁM", "d060": 10.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 10, "total": 10.4, "rounds": 2.2, "n060": 71, "n070": null},
    {"fabric": "ZJ14299A", "shade": "P193821_01", "color": "米白/ TRẮNG NGÀ", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.4, "total": 13.4, "rounds": 1.6, "n060": 62, "n070": null},
    {"fabric": "ZJ14299A", "shade": "P193822_01", "color": "蓝色/ XANH DƯƠNG", "d060": 14, "d070": null, "w060": "P80", "w070": null, "mtotal": 13.6, "total": 14, "rounds": 1.6, "n060": 30, "n070": null},
    {"fabric": "ZJ14299A", "shade": "P193823_01", "color": "深啡/ NÂU ĐẬM", "d060": 12.2, "d070": 9.5, "w060": "P80", "w070": "P80", "mtotal": 20.7, "total": 21.7, "rounds": 1, "n060": 22, "n070": 20},
    {"fabric": "ZJ14299A", "shade": "P193824_01", "color": "暗紫/ TÍM ĐẬM", "d060": 12.7, "d070": 9.5, "w060": "P80", "w070": "P80", "mtotal": 21, "total": 22.2, "rounds": 0.9, "n060": 32, "n070": 25},
    {"fabric": "ZJ14299A", "shade": "P193825_01", "color": "酒红色/ RƯỢU VANG", "d060": 12.7, "d070": 9.1, "w060": "P80", "w070": "P80", "mtotal": 21.2, "total": 21.8, "rounds": 1, "n060": 23, "n070": 20},
    {"fabric": "ZJ14299A", "shade": "P193826_01", "color": "黑色/ ĐEN", "d060": 12.2, "d070": 9.2, "w060": "P80", "w070": "P80", "mtotal": 20.2, "total": 21.4, "rounds": 1, "n060": 182, "n070": 159},
    {"fabric": "ZJ14299A", "shade": "P193827_01", "color": "浅灰色/ XÁM", "d060": 16.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 15.9, "total": 16.7, "rounds": 1.3, "n060": 44, "n070": null},
    {"fabric": "ZJ14299A", "shade": "P193829_01", "color": "深绿/ XANH LÁ", "d060": 13, "d070": 10.5, "w060": "P80", "w070": "P80", "mtotal": 22.2, "total": 23.5, "rounds": 0.9, "n060": 11, "n070": 10},
    {"fabric": "ZJ14299A", "shade": "P195532_01", "color": "深棕/BROWN", "d060": 12.3, "d070": 8.8, "w060": "P80", "w070": "中位数", "mtotal": 20.6, "total": 21.1, "rounds": 1, "n060": 11, "n070": 9},
    {"fabric": "ZJ14299A", "shade": "P195880_01", "color": "深 红/ ĐỎ", "d060": 12.5, "d070": 8.7, "w060": "中位数", "w070": "中位数", "mtotal": 21.2, "total": 21.2, "rounds": 1, "n060": 2, "n070": 2},
    {"fabric": "ZJ14299A", "shade": "P197096_01", "color": "深绿/ GREEN", "d060": 12, "d070": 8.1, "w060": "中位数", "w070": "中位数", "mtotal": 20.1, "total": 20.1, "rounds": 1, "n060": 3, "n070": 3},

    // ---- ZJ14487A (1) ----
    {"fabric": "ZJ14487A", "shade": "C137694_01", "color": "白色 MÀU TRANG", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 1, "n070": null},

    // ---- ZJ14500A (1) ----
    {"fabric": "ZJ14500A", "shade": "C137396_57", "color": "白色TRẮNG", "d060": 9.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.2, "total": 9.6, "rounds": 2.4, "n060": 88, "n070": null},

    // ---- ZJ14501A (1) ----
    {"fabric": "ZJ14501A", "shade": "C137396_58", "color": "白TRẮNG", "d060": 5.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.1, "total": 5.1, "rounds": 4.6, "n060": 2, "n070": null},

    // ---- ZJ14572A (1) ----
    {"fabric": "ZJ14572A", "shade": "P197077_01", "color": "黑ĐEN", "d060": 12.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 1, "n070": null},

    // ---- ZJ14582A (9) ----
    {"fabric": "ZJ14582A", "shade": "C137396_02", "color": "漂白/TRẮNG", "d060": 8.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.1, "total": 8.6, "rounds": 2.6, "n060": 314, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P164808_15", "color": "寶藍/MÀU XANH NGỌC BÍCH", "d060": 11.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.1, "total": 11.6, "rounds": 1.9, "n060": 166, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P164809_04", "color": "黑/MÀU ĐEN", "d060": 12.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 12.9, "rounds": 1.7, "n060": 648, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P166157_11", "color": "卡其/BEIGE", "d060": 11.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.4, "total": 11.7, "rounds": 1.9, "n060": 36, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P196124_01", "color": "中灰/MEDIUM GRAY", "d060": 12, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.9, "total": 12, "rounds": 1.9, "n060": 55, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P196125_01", "color": "暗藍/BLUE", "d060": 11, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.7, "total": 11, "rounds": 2, "n060": 34, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P197969_01", "color": "深棕/DARK BROWN", "d060": 11.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 10, "total": 11.2, "rounds": 2, "n060": 33, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P200023_01", "color": "深綠XANH ĐẬM", "d060": 11.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.1, "total": 11.4, "rounds": 2, "n060": 18, "n070": null},
    {"fabric": "ZJ14582A", "shade": "P201677_01", "color": "暗藍XANH ĐẬM", "d060": 10.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.3, "total": 10.7, "rounds": 2.1, "n060": 11, "n070": null},

    // ---- ZJ14658A (2) ----
    {"fabric": "ZJ14658A", "shade": "C130513_46", "color": "白TRẮNG", "d060": 4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4, "total": 4, "rounds": 5.9, "n060": 1, "n070": null},
    {"fabric": "ZJ14658A", "shade": "C137691_34", "color": "白 MÀU TR?NG", "d060": 5.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.8, "total": 5.8, "rounds": 4, "n060": 4, "n070": null},

    // ---- ZJ14658G (2) ----
    {"fabric": "ZJ14658G", "shade": "C137691_34", "color": "白", "d060": 5.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.3, "total": 5.3, "rounds": 4.4, "n060": 7, "n070": null},
    {"fabric": "ZJ14658G", "shade": "PSBLH_79", "color": "半漂", "d060": 1.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 1.8, "total": 1.8, "rounds": 13.2, "n060": 3, "n070": null},

    // ---- ZJ14666A (13) ----
    {"fabric": "ZJ14666A", "shade": "C137222_19", "color": "白/WHITE", "d060": 7.6, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.2, "total": 7.6, "rounds": 3, "n060": 88, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P139123_01", "color": "淺卡其/NATURAL", "d060": 13.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.4, "total": 13.2, "rounds": 1.7, "n060": 33, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P153363_40", "color": "黑/BLACK", "d060": 13.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.4, "total": 13.1, "rounds": 1.7, "n060": 324, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P172085_01", "color": "霧灰/LIGHT GRAY", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 9, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P172908_01", "color": "棕啡/BROWN", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P173285_01", "color": "木灰/KHAKI", "d060": 13.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.3, "total": 13.3, "rounds": 1.7, "n060": 3, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P178857_01", "color": "青杏/YELLOW", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P178872_04", "color": "棕啡/DARK BROWN", "d060": 14.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.1, "total": 14.1, "rounds": 1.6, "n060": 7, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P195853_01", "color": "淺灰紅/PINK", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 2, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P196029_01", "color": "淺藍/LIGHT BLUE", "d060": 13.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.7, "total": 13.7, "rounds": 1.6, "n060": 19, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P196131_01", "color": "中灰/DARK GRAY", "d060": 16.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 16.1, "total": 16.9, "rounds": 1.3, "n060": 92, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P197878_01", "color": "淺灰綠/LIGHT BLUE", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZJ14666A", "shade": "P203909_01", "color": "酒紫 RƯỢU VANG TÍM", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 3, "n070": null},

    // ---- ZJ14685A (2) ----
    {"fabric": "ZJ14685A", "shade": "C108088_18", "color": "白 MAU TRANG", "d060": 5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5, "total": 5, "rounds": 4.7, "n060": 1, "n070": null},
    {"fabric": "ZJ14685A", "shade": "P03Z704_13", "color": "黑 MAU DEN", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},

    // ---- ZJ14688A (1) ----
    {"fabric": "ZJ14688A", "shade": "P192295_01", "color": "米白 MÀU TRANG", "d060": 6.1, "d070": 5.5, "w060": "中位数", "w070": "中位数", "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": 1},

    // ---- ZJ14709A (31) ----
    {"fabric": "ZJ14709A", "shade": "C189391_01", "color": "白 MAU TRANG", "d060": 5.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.1, "total": 5.1, "rounds": 4.6, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197081_03", "color": "磚紅ĐỎ GẠCH", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197082_01", "color": "深蓝/MÀU XANH ĐẬM", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197083_01", "color": "淺藍/MÀU XANH NHẠT", "d060": 5.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.5, "total": 5.5, "rounds": 4.2, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197084_01", "color": "浅灰/XÁM NHẠT", "d060": 20.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 20.5, "total": 20.5, "rounds": 1, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197085_01", "color": "浅灰绿/XÁM NHẠT-XANH LÁ CÂY", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197086_01", "color": "欖綠/MÀU XANH LÁ", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197088_01", "color": "深棕色NÂU SẪM", "d060": 16.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.6, "total": 16.6, "rounds": 1.3, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197089_01", "color": "中灰 /XÁM TRUNG BÌNH", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197090_01", "color": "淺灰 XAM NHAT", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 3, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197091_01", "color": "深彩蓝 MAU XANH", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197092_01", "color": "夜宝蓝/XANH SAPPHIRE ĐÊM", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P197605_02", "color": "宝蓝ĐÁ SAPPHIRE", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 7, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198072_01", "color": "彩藍MÀU XANH ĐẦY MÀU SẮC", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 7, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198073_01", "color": "淺灰藍XÁM NHẠT XANH LAM", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 7, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198074_01", "color": "宝蓝ĐÁ SAPPHIRE", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 7, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198075_01", "color": "彩藍MÀU XANH ĐẦY MÀU SẮC", "d060": 11.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.9, "total": 11.9, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198356_03", "color": "黑ĐEN", "d060": 12.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.4, "total": 12.3, "rounds": 1.8, "n060": 30, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198356_07", "color": "黑 MÀU ĐEN", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 8, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P198357_02", "color": "夜寶藍 — XANH SAPPHIRE ĐẬM (XANH", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 4, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P199449_02", "color": "葉綠DIỆP LỤC", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P199563_01", "color": "灰绿XÁM XANH", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 3, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P199564_01", "color": "深灰XÁM ĐẬM", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P199565_01", "color": "棕色MÀU NÂU", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P202423_02", "color": "欖綠 — XANH Ô LIU", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P202424_02", "color": "暗藍 — XANH LAM ĐẬM", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P202426_02", "color": "暗湖藍 — XANH HỒ ĐẬM", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 2, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P202428_01", "color": "中彩藍 — XANH LAM TRUNG BÌNH", "d060": 6.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.2, "total": 6.2, "rounds": 3.7, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P202429_01", "color": "翠綠 XANH LỤC BẢO", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P202438_03", "color": "天藍XANH DA TR?I", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZJ14709A", "shade": "P207310_02", "color": "深灰XÁM ĐẬM", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},

    // ---- ZJ14710A (2) ----
    {"fabric": "ZJ14710A", "shade": "P198356_06", "color": "黑MÀU ĐEN", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "ZJ14710A", "shade": "P206650_01", "color": "淺藍 XANH NHẠT", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 3, "n070": null},

    // ---- ZJ14754A (7) ----
    {"fabric": "ZJ14754A", "shade": "C130560_26", "color": "白 MAU TRANG", "d060": 6.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.8, "total": 6.8, "rounds": 3.4, "n060": 3, "n070": null},
    {"fabric": "ZJ14754A", "shade": "P02A798_29", "color": "寶藍 MAU XANH", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "ZJ14754A", "shade": "P124893_89", "color": "黑/ MÀU ĐEN", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 9, "n070": null},
    {"fabric": "ZJ14754A", "shade": "P159142_10", "color": "淺藍 MAU XANH", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 4, "n070": null},
    {"fabric": "ZJ14754A", "shade": "P164791_14", "color": "中彩藍XỔ SỐ XANH", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 6, "n070": null},
    {"fabric": "ZJ14754A", "shade": "P167140_03", "color": "卡其 MÀU KAKI", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 5, "n070": null},
    {"fabric": "ZJ14754A", "shade": "P196002_03", "color": "淺黃VÀNG NHẠT", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 4, "n070": null},

    // ---- ZJ14761A (1) ----
    {"fabric": "ZJ14761A", "shade": "P193396_01", "color": "暗藍 MÀU XANH", "d060": 8.9, "d070": 15.2, "w060": "中位数", "w070": "中位数", "mtotal": 24.1, "total": 24.1, "rounds": 0.8, "n060": 1, "n070": 1},

    // ---- ZJ14764A (2) ----
    {"fabric": "ZJ14764A", "shade": "P04A345_81", "color": "深灰/MÀU XÁM ĐẬM", "d060": 8.9, "d070": 13.4, "w060": "P80", "w070": "P80", "mtotal": 20.7, "total": 22.3, "rounds": 0.9, "n060": 58, "n070": 38},
    {"fabric": "ZJ14764A", "shade": "P103652_56", "color": "花灰藍/XANH XÁM", "d060": 11.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 11, "total": 11.5, "rounds": 1.9, "n060": 69, "n070": null},

    // ---- ZJ14795A (5) ----
    {"fabric": "ZJ14795A", "shade": "P200348_01", "color": "深灰蓝XÁM XANH ĐẬM", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ14795A", "shade": "P200359_02", "color": "米黄MÀU BE", "d060": 8.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.6, "total": 8.6, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ14795A", "shade": "P200371_01", "color": "深棕NÂU SẪM", "d060": 12.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJ14795A", "shade": "P200486_01", "color": "米白 TRẮNG NHẠT", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZJ14795A", "shade": "P200878_01", "color": "浅灰色 XÁM NHẠT", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},

    // ---- ZJ14864A (2) ----
    {"fabric": "ZJ14864A", "shade": "C137396_02", "color": "漂白/TRẮNG", "d060": 6.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.5, "total": 6.5, "rounds": 3.5, "n060": 2, "n070": null},
    {"fabric": "ZJ14864A", "shade": "C137396_73", "color": "白 MÀU TRANG", "d060": 7.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.2, "total": 7.8, "rounds": 2.9, "n060": 570, "n070": null},

    // ---- ZJ14875A (1) ----
    {"fabric": "ZJ14875A", "shade": "P199529_02", "color": "黑/BLACK", "d060": 7.9, "d070": 10.4, "w060": "中位数", "w070": "中位数", "mtotal": 18.3, "total": 18.3, "rounds": 1.2, "n060": 1, "n070": 1},

    // ---- ZJ14879A (1) ----
    {"fabric": "ZJ14879A", "shade": "P185861_04", "color": "寶藍ĐÁ SAPPHIRE", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- ZJ14908A (6) ----
    {"fabric": "ZJ14908A", "shade": "P200359_02", "color": "米黄MÀU BE", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "ZJ14908A", "shade": "P200371_02", "color": "深棕NÂU SẪM", "d060": 2.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 2.3, "total": 2.3, "rounds": 10.3, "n060": 1, "n070": null},
    {"fabric": "ZJ14908A", "shade": "P200486_02", "color": "米白 TRẮNG NHẠT", "d060": 5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5, "total": 5, "rounds": 4.7, "n060": 1, "n070": null},
    {"fabric": "ZJ14908A", "shade": "P200487_02", "color": "黑 ĐEN", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "ZJ14908A", "shade": "P200877_01", "color": "宝蓝 ĐÁ SAPPHIRE", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ14908A", "shade": "P200878_02", "color": "浅灰色 XÁM NHẠT", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},

    // ---- ZJ14984A (1) ----
    {"fabric": "ZJ14984A", "shade": "C189550_02", "color": "白 MÀU TRANG", "d060": 3.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 3.6, "total": 3.6, "rounds": 6.5, "n060": 1, "n070": null},

    // ---- ZJ15037A (68) ----
    {"fabric": "ZJ15037A", "shade": "C189593_01", "color": "漂白- TẨY TRẮNG", "d060": 2.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 2.6, "total": 2.6, "rounds": 9.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P124614_03", "color": "浅蓝色 XANH NHẠT", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 7, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P125316_04", "color": "浅灰绿 - XANH XÁM NHẠT", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P152494_02", "color": "灰綠 - XÁM LỤC", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P167182_02", "color": "浅灰蓝 - XÁM XANH NHẠT", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P192706_02", "color": "粉紅 - MÀU HỒNG", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P203549_01", "color": "膚色MÀU DA", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P203561_01", "color": "黑ĐEN", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204130_01", "color": "墨綠色XANH ĐẬM", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204561_01", "color": "TRẮNG NGÀ 米白", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 9, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204562_01", "color": "HỒNG 粉红", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204562_02", "color": "粉红 - HỒNG", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204563_01", "color": "XANH HẢI QUÂN 藏蓝", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 3, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204563_02", "color": "藏蓝 - XANH HẢI QUÂN", "d060": 9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9, "total": 9, "rounds": 2.5, "n060": 3, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204565_01", "color": "XANH LÁ CÂY ĐẬM 深绿", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204566_01", "color": "XANH HOÀNG GIA 宝蓝", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204566_02", "color": "宝蓝 - XANH HOÀNG GIA", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 5, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204672_01", "color": "灰红 ĐỎ XÁM", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204673_01", "color": "灰紫蓝 XANH TÍM XÁM", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204673_02", "color": "灰紫蓝 XANH TÍM XÁM", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204674_01", "color": "深棕 NÂM ĐẬM", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204825_01", "color": "浅粉红- MÀU HỒNG", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204826_01", "color": "浅粉红 MÀU HỒNG", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204892_01", "color": "浅灰兰HOA LAN MÀU XÁM NHẠT", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204893_01", "color": "深绿XANH ĐẬM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204894_01", "color": "灰红ĐỎ XÁM", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 3, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204895_01", "color": "酒红MÀU ĐỎ RƯỢU VANG", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204896_01", "color": "天蓝MÀU XANH DA TRỜI", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204897_01", "color": "浅绿XANH LÁ NHẠT", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204898_01", "color": "浅紫MÀU TÍM NHẠT", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204899_01", "color": "粉红HỒNG", "d060": 5.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.5, "total": 5.5, "rounds": 4.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204911_01", "color": "膚色 MÀU DA", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 5, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P204912_01", "color": "黑 ĐEN", "d060": 8.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.5, "total": 8.9, "rounds": 2.5, "n060": 11, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P205125_01", "color": "浅蓝MÀU XANH NHẠT", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 3, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P205127_01", "color": "深灰绿MÀU XÁM XANH ĐẬM", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 4, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P205204_01", "color": "浅黄 MÀU VÀNG", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206150_01", "color": "浅粉红 - HỒNG NHẠT", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206151_01", "color": "浅黄 - VÀNG NHẠT", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206152_01", "color": "浅蓝 - XANH NHẠT", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 3, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206153_01", "color": "浅粉红 - HỒNG NHẠT", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 3, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206153_02", "color": "浅粉红 - HỒNG NHẠT", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206235_01", "color": "米黄 MÀU BE", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206235_02", "color": "米黄 - MÀU BE", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206236_01", "color": "浅黄 VÀNG NHẠT", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206237_01", "color": "粉红 HỒNG", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206238_01", "color": "宝蓝 XANH LAM ĐẬM", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206337_01", "color": "深兰 MÀU XANH ĐẬM", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 4, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206337_02", "color": "深兰 MÀU XANH ĐẬM", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206530_02", "color": "橙色 -MÀU CAM", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206533_03", "color": "浅紫 - MÀU TÍM", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206623_01", "color": "淺灰 - XÁM NHẠT", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206624_01", "color": "中啡 - NÂU NHẠT", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206625_01", "color": "灰藍 - XÁM XANH", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206625_02", "color": "灰藍 - XÁM XANH", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206626_01", "color": "淺紫 - TÍM NHẠT", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P206627_01", "color": "米白 - TRẮNG NGÀ", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 6, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P207657_02", "color": "淺灰藍 - XANH LAM XÁM NHẠT", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P207657_03", "color": "淺灰藍 MÀU XANH", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P208448_01", "color": "大紅 - MÀU ĐỎ", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P209076_02", "color": "淺紫 - TÍM NHẠT", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P209154_02", "color": "桃肉 - MÀU HỒNG ĐÀO", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P209156_02", "color": "酒紫紅 - ĐỎ TÍM RƯỢU VANG", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P209692_02", "color": "棕啡 - MÀU NÂU", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P210317_01", "color": "黑 - ĐEN", "d060": 7.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.2, "total": 7.2, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P210318_01", "color": "酒啡紅 - ĐỎ NÂU RƯỢU VANG", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P211536_01", "color": "白 - MÀU TRẮNG", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 2, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P211607_01", "color": "淺黃 VÀNG NHẠT", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJ15037A", "shade": "P211608_01", "color": "淺灰藍 - XANH LAM XÁM NHẠT", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 2, "n070": null},

    // ---- ZJ15057A (21) ----
    {"fabric": "ZJ15057A", "shade": "P193819_01", "color": "藏蓝/NAVY", "d060": 13.2, "d070": 10.5, "w060": "P80", "w070": "P80", "mtotal": 22.7, "total": 23.7, "rounds": 0.9, "n060": 45, "n070": 39},
    {"fabric": "ZJ15057A", "shade": "P193820_01", "color": "中灰/XÁM", "d060": 11.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.7, "total": 11.1, "rounds": 2, "n060": 150, "n070": null},
    {"fabric": "ZJ15057A", "shade": "P193821_01", "color": "米白/ TRẮNG NGÀ", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.9, "total": 13.4, "rounds": 1.6, "n060": 179, "n070": null},
    {"fabric": "ZJ15057A", "shade": "P193823_01", "color": "深啡/ NÂU ĐẬM", "d060": 13.2, "d070": 10.8, "w060": "P80", "w070": "P80", "mtotal": 21.7, "total": 24, "rounds": 0.9, "n060": 30, "n070": 23},
    {"fabric": "ZJ15057A", "shade": "P193824_03", "color": "暗紫/DARK PURPLE", "d060": 15.2, "d070": 10.7, "w060": "P80", "w070": "P80", "mtotal": 25.2, "total": 25.9, "rounds": 0.8, "n060": 58, "n070": 50},
    {"fabric": "ZJ15057A", "shade": "P193825_01", "color": "酒红色/ RƯỢU VANG", "d060": 12.5, "d070": 10, "w060": "中位数", "w070": "中位数", "mtotal": 22.5, "total": 22.5, "rounds": 0.9, "n060": 9, "n070": 9},
    {"fabric": "ZJ15057A", "shade": "P193826_01", "color": "黑色/ ĐEN", "d060": 13.4, "d070": 10, "w060": "P80", "w070": "P80", "mtotal": 22.2, "total": 23.4, "rounds": 0.9, "n060": 307, "n070": 287},
    {"fabric": "ZJ15057A", "shade": "P193827_01", "color": "浅灰色/ XÁM", "d060": 15.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 15.7, "total": 15.9, "rounds": 1.4, "n060": 15, "n070": null},
    {"fabric": "ZJ15057A", "shade": "P203261_01", "color": "暗紫/DARK PURPLE", "d060": 13.5, "d070": 9.7, "w060": "中位数", "w070": "中位数", "mtotal": 23.2, "total": 23.2, "rounds": 0.9, "n060": 9, "n070": 9},
    {"fabric": "ZJ15057A", "shade": "P203318_01", "color": "紫色/PURPLE", "d060": 13.7, "d070": 9.2, "w060": "P80", "w070": "P80", "mtotal": 21.5, "total": 22.9, "rounds": 0.9, "n060": 19, "n070": 19},
    {"fabric": "ZJ15057A", "shade": "P203319_01", "color": "桃红/PINK", "d060": 15.8, "d070": 8.7, "w060": "P80", "w070": "P80", "mtotal": 23.8, "total": 24.5, "rounds": 0.8, "n060": 20, "n070": 15},
    {"fabric": "ZJ15057A", "shade": "P203320_01", "color": "粉红/PINK", "d060": 16, "d070": 8.6, "w060": "P80", "w070": "P80", "mtotal": 23.4, "total": 24.6, "rounds": 0.8, "n060": 43, "n070": 35},
    {"fabric": "ZJ15057A", "shade": "P203321_01", "color": "深玫红/RED", "d060": 13.4, "d070": 10.6, "w060": "P80", "w070": "P80", "mtotal": 23, "total": 24, "rounds": 0.9, "n060": 12, "n070": 11},
    {"fabric": "ZJ15057A", "shade": "P203322_01", "color": "深湖绿/DARK GREEN", "d060": 13.5, "d070": 9.7, "w060": "P80", "w070": "中位数", "mtotal": 22.3, "total": 23.2, "rounds": 0.9, "n060": 10, "n070": 8},
    {"fabric": "ZJ15057A", "shade": "P203325_01", "color": "榄绿/OLIVE", "d060": 13.1, "d070": 10.2, "w060": "P80", "w070": "P80", "mtotal": 22.3, "total": 23.3, "rounds": 0.9, "n060": 10, "n070": 11},
    {"fabric": "ZJ15057A", "shade": "P203326_01", "color": "卡其/BEIGE", "d060": 14.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 14, "total": 14.4, "rounds": 1.5, "n060": 61, "n070": null},
    {"fabric": "ZJ15057A", "shade": "P203591_01", "color": "浅绿/GREEN", "d060": 10, "d070": 7.6, "w060": "P80", "w070": "P80", "mtotal": 16.1, "total": 17.6, "rounds": 1.2, "n060": 18, "n070": 19},
    {"fabric": "ZJ15057A", "shade": "P203592_01", "color": "该榄绿/DARK GREEN", "d060": 13.1, "d070": 9.1, "w060": "P80", "w070": "中位数", "mtotal": 21.7, "total": 22.2, "rounds": 0.9, "n060": 12, "n070": 9},
    {"fabric": "ZJ15057A", "shade": "P203593_01", "color": "木啡/BROWN", "d060": 9.3, "d070": 10.7, "w060": "P80", "w070": "P80", "mtotal": 19, "total": 20, "rounds": 1.1, "n060": 34, "n070": 34},
    {"fabric": "ZJ15057A", "shade": "P203904_01", "color": "黄色/YELLOW", "d060": 9.4, "d070": 7, "w060": "P80", "w070": "P80", "mtotal": 15.4, "total": 16.4, "rounds": 1.3, "n060": 20, "n070": 23},
    {"fabric": "ZJ15057A", "shade": "P203905_01", "color": "深绿/DARK GREEN", "d060": 13.2, "d070": 8.5, "w060": "P80", "w070": "P80", "mtotal": 20.7, "total": 21.7, "rounds": 1, "n060": 19, "n070": 18},

    // ---- ZJ15249A (8) ----
    {"fabric": "ZJ15249A", "shade": "C137396_02", "color": "漂白/TRẮNG", "d060": 8.5, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.1, "total": 8.5, "rounds": 2.7, "n060": 194, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P164808_15", "color": "寶藍/MÀU XANH NGỌC BÍCH", "d060": 11.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.1, "total": 11.7, "rounds": 1.9, "n060": 32, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P164809_04", "color": "黑/MÀU ĐEN", "d060": 12.7, "d070": null, "w060": "P80", "w070": null, "mtotal": 12, "total": 12.7, "rounds": 1.7, "n060": 315, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P166157_11", "color": "卡其/BEIGE", "d060": 11.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.7, "total": 11.2, "rounds": 2, "n060": 77, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P196125_03", "color": "暗藍/XANH ĐẬM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 6, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P198703_01", "color": "棕啡NÂU ĐỎ", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P200023_02", "color": "欖綠 XANH", "d060": 13.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.3, "total": 13.1, "rounds": 1.7, "n060": 15, "n070": null},
    {"fabric": "ZJ15249A", "shade": "P208486_01", "color": "紅MÀU ĐỎ", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},

    // ---- ZJ15250A (2) ----
    {"fabric": "ZJ15250A", "shade": "P04A345_81", "color": "深灰/MÀU XÁM ĐẬM", "d060": 8.5, "d070": 13.3, "w060": "P80", "w070": "P80", "mtotal": 21, "total": 21.8, "rounds": 1, "n060": 23, "n070": 16},
    {"fabric": "ZJ15250A", "shade": "P103652_56", "color": "花灰藍/XANH XÁM", "d060": 11.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.9, "total": 11.4, "rounds": 2, "n060": 25, "n070": null},

    // ---- ZJ15277A (6) ----
    {"fabric": "ZJ15277A", "shade": "P204918_01", "color": "黑色/BLACK", "d060": 13.8, "d070": 8.9, "w060": "P80", "w070": "P80", "mtotal": 21.4, "total": 22.7, "rounds": 0.9, "n060": 17, "n070": 17},
    {"fabric": "ZJ15277A", "shade": "P204919_01", "color": "米啡/BEIGE", "d060": 10.6, "d070": 6.7, "w060": "中位数", "w070": "中位数", "mtotal": 17.3, "total": 17.3, "rounds": 1.2, "n060": 2, "n070": 2},
    {"fabric": "ZJ15277A", "shade": "P204919_01", "color": "花驼色/BEIGE", "d060": 11, "d070": 9.3, "w060": "P80", "w070": "P80", "mtotal": 18.7, "total": 20.3, "rounds": 1, "n060": 16, "n070": 15},
    {"fabric": "ZJ15277A", "shade": "P206710_01", "color": "深紫/DARK PURPLE", "d060": 15.7, "d070": 8.8, "w060": "P80", "w070": "P80", "mtotal": 23, "total": 24.5, "rounds": 0.8, "n060": 15, "n070": 13},
    {"fabric": "ZJ15277A", "shade": "P206712_01", "color": "深灰/DARK GRAY", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.9, "total": 13.4, "rounds": 1.6, "n060": 19, "n070": null},
    {"fabric": "ZJ15277A", "shade": "P207978_01", "color": "红色/RED", "d060": 9.9, "d070": 6.7, "w060": "中位数", "w070": "中位数", "mtotal": 16.6, "total": 16.6, "rounds": 1.3, "n060": 1, "n070": 1},

    // ---- ZJ15283A (19) ----
    {"fabric": "ZJ15283A", "shade": "C137222_19", "color": "白/WHITE", "d060": 7.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.1, "total": 7.4, "rounds": 3.1, "n060": 15, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P139123_01", "color": "淺卡其/NATURAL", "d060": 13.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.2, "total": 13.2, "rounds": 1.7, "n060": 3, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P153363_40", "color": "黑/BLACK", "d060": 13.4, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.5, "total": 13.4, "rounds": 1.6, "n060": 59, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P172085_01", "color": "霧灰/LIGHT GRAY", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 2, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P172251_02", "color": "淺粉紅 HỒNG NHẠT", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P173285_01", "color": "木灰/KHAKI", "d060": 13.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 5, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P178872_02", "color": "棕啡MÀU NÂU CÀ PHÊ", "d060": 18.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 18.1, "total": 18.1, "rounds": 1.2, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P178872_04", "color": "棕啡/DARK BROWN", "d060": 16.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 16.8, "total": 16.8, "rounds": 1.3, "n060": 8, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P196131_01", "color": "中灰/DARK GRAY", "d060": 15.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 2, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P197878_01", "color": "淺灰綠/LIGHT BLUE", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P204490_02", "color": "煙灰 XÁM KHÓI", "d060": 12.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.6, "total": 12.1, "rounds": 1.8, "n060": 59, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P207756_01", "color": "枯綠 XANH HÉO", "d060": 10, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10, "total": 10, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P207757_01", "color": "淺黃 VÀNG NHẠT", "d060": 7.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.3, "total": 7.3, "rounds": 3.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P207758_01", "color": "灰綠 XÁM XANH", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P207759_01", "color": "淺紫 TÍM NHẠT", "d060": 9.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.5, "total": 9.5, "rounds": 2.4, "n060": 4, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P207760_01", "color": "淺藍綠 XANH LỤC LAM NHẠT", "d060": 8.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.4, "total": 8.4, "rounds": 2.7, "n060": 1, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P207761_01", "color": "米黃 MÀU BE", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 4, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P208085_02", "color": "淺粉紅 - HỒNG NHẠT", "d060": 10.3, "d070": null, "w060": "P80", "w070": null, "mtotal": 9.7, "total": 10.3, "rounds": 2.2, "n060": 25, "n070": null},
    {"fabric": "ZJ15283A", "shade": "P209475_01", "color": "淺藍/ LIGHT BLUE", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 4, "n070": null},

    // ---- ZJ15323A (1) ----
    {"fabric": "ZJ15323A", "shade": "C137588_01", "color": "白/TRẮNG", "d060": 5.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.3, "total": 5.3, "rounds": 4.4, "n060": 4, "n070": null},

    // ---- ZJ15449A (1) ----
    {"fabric": "ZJ15449A", "shade": "P210516_01", "color": "黑色/BLACK", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 1, "n070": null},

    // ---- ZJ15503A (2) ----
    {"fabric": "ZJ15503A", "shade": "P212060_01", "color": "灰粉/PINK", "d060": 15, "d070": 7.8, "w060": "中位数", "w070": "中位数", "mtotal": 22.8, "total": 22.8, "rounds": 0.9, "n060": 2, "n070": 3},
    {"fabric": "ZJ15503A", "shade": "P212061_01", "color": "卡其棕/BROWN", "d060": 11.7, "d070": 9.5, "w060": "中位数", "w070": "中位数", "mtotal": 21.2, "total": 21.2, "rounds": 1, "n060": 2, "n070": 4},

    // ---- ZJH0028A (2) ----
    {"fabric": "ZJH0028A", "shade": "P164175_01", "color": "深彩藍/寶藍", "d060": 7, "d070": 10.2, "w060": "中位数", "w070": "中位数", "mtotal": 17.2, "total": 17.2, "rounds": 1.2, "n060": 2, "n070": 1},
    {"fabric": "ZJH0028A", "shade": "P164228_01", "color": "碳灰MÀU XÁM ĐẬM/黑ĐEN", "d060": 6.6, "d070": 10.3, "w060": "中位数", "w070": "中位数", "mtotal": 16.9, "total": 16.9, "rounds": 1.3, "n060": 4, "n070": 3},

    // ---- ZJH0030A (3) ----
    {"fabric": "ZJH0030A", "shade": "P188938_01", "color": "夜藍NIGHT BLUE/暗藍DARK BLUE", "d060": 7.2, "d070": 13.1, "w060": "中位数", "w070": "中位数", "mtotal": 20.3, "total": 20.3, "rounds": 1, "n060": 1, "n070": 2},
    {"fabric": "ZJH0030A", "shade": "P190161_01", "color": "黑ÐEN/中灰XÁM ÐÂM", "d060": 6.7, "d070": 11.2, "w060": "中位数", "w070": "中位数", "mtotal": 17.9, "total": 17.9, "rounds": 1.2, "n060": 3, "n070": 3},
    {"fabric": "ZJH0030A", "shade": "P199128_01", "color": "深灰DARK GRAY/中灰GRAY", "d060": 8.1, "d070": 16.7, "w060": "中位数", "w070": "中位数", "mtotal": 24.8, "total": 24.8, "rounds": 0.8, "n060": 1, "n070": 1},

    // ---- ZJH0033A (1) ----
    {"fabric": "ZJH0033A", "shade": "P200137_01", "color": "DG深欖綠/MG枯綠 MAU XANH", "d060": 5.7, "d070": 12.9, "w060": "中位数", "w070": "中位数", "mtotal": 18.6, "total": 18.6, "rounds": 1.1, "n060": 1, "n070": 2},

    // ---- ZJH0034A (3) ----
    {"fabric": "ZJH0034A", "shade": "P188938_01", "color": "夜藍NIGHT BLUE/暗藍DARK BLUE", "d060": 5.7, "d070": 14.1, "w060": "P80", "w070": "P80", "mtotal": 17.7, "total": 19.8, "rounds": 1.1, "n060": 16, "n070": 12},
    {"fabric": "ZJH0034A", "shade": "P190161_01", "color": "黑ÐEN/中灰XÁM ÐÂM", "d060": 5.6, "d070": 12.4, "w060": "中位数", "w070": "中位数", "mtotal": 18, "total": 18, "rounds": 1.2, "n060": 5, "n070": 5},
    {"fabric": "ZJH0034A", "shade": "P203835_01", "color": "LE淺灰/LE淺灰 XÁM NHẠT LE / XÁM", "d060": 5.2, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 6, "n070": 7},

    // ---- ZJH0035A (2) ----
    {"fabric": "ZJH0035A", "shade": "P164175_01", "color": "深彩藍/寶藍", "d060": 5.8, "d070": 11.3, "w060": "中位数", "w070": "中位数", "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 6, "n070": 6},
    {"fabric": "ZJH0035A", "shade": "P164228_01", "color": "碳灰MÀU XÁM ĐẬM/黑ĐEN", "d060": 8.5, "d070": 13.1, "w060": "P80", "w070": "中位数", "mtotal": 20.4, "total": 21.6, "rounds": 1, "n060": 11, "n070": 5},

    // ---- ZJH0037A (3) ----
    {"fabric": "ZJH0037A", "shade": "P206111_01", "color": "黑/中灰 ĐEN/XÁM VỪA", "d060": 5.7, "d070": 14.2, "w060": "P80", "w070": "P80", "mtotal": 17.6, "total": 19.9, "rounds": 1.1, "n060": 15, "n070": 10},
    {"fabric": "ZJH0037A", "shade": "P206112_01", "color": "酒紫/暗紫 TÍM RƯỢU VANG/TÍM ĐẬM", "d060": 4.8, "d070": 13, "w060": "中位数", "w070": "中位数", "mtotal": 17.8, "total": 17.8, "rounds": 1.2, "n060": 5, "n070": 3},
    {"fabric": "ZJH0037A", "shade": "P206114_01", "color": "暗藍/灰藍XANH ĐẬM / XANH XÁM", "d060": 4.9, "d070": 13.4, "w060": "中位数", "w070": "中位数", "mtotal": 18.3, "total": 18.3, "rounds": 1.2, "n060": 5, "n070": 3},

    // ---- ZJM0411A (7) ----
    {"fabric": "ZJM0411A", "shade": "P193400_01", "color": "黑/ MÀU ÐEN", "d060": 9.7, "d070": 10.8, "w060": "P80", "w070": "中位数", "mtotal": 20.4, "total": 20.5, "rounds": 1, "n060": 11, "n070": 8},
    {"fabric": "ZJM0411A", "shade": "P202621_01", "color": "褐紅 MÀU ĐỎ NÂU", "d060": 10.3, "d070": 11, "w060": "中位数", "w070": "中位数", "mtotal": 21.3, "total": 21.3, "rounds": 1, "n060": 2, "n070": 1},
    {"fabric": "ZJM0411A", "shade": "P202622_01", "color": "暗雀藍 MÀU XANH LAM ĐẬM", "d060": 10.4, "d070": 13.4, "w060": "中位数", "w070": "中位数", "mtotal": 23.8, "total": 23.8, "rounds": 0.9, "n060": 5, "n070": 6},
    {"fabric": "ZJM0411A", "shade": "P203736_01", "color": "灰藍 MÀU XANH XÁM", "d060": 11, "d070": 12.1, "w060": "中位数", "w070": "中位数", "mtotal": 23.1, "total": 23.1, "rounds": 0.9, "n060": 4, "n070": 2},
    {"fabric": "ZJM0411A", "shade": "P204051_01", "color": "雀綠XANH NGỌC LỤC BẢO", "d060": 10.4, "d070": 12.2, "w060": "中位数", "w070": "中位数", "mtotal": 22.6, "total": 22.6, "rounds": 0.9, "n060": 3, "n070": 2},
    {"fabric": "ZJM0411A", "shade": "P204433_01", "color": "酒紫紅MÀU TÍM RƯỢU VANG", "d060": 10.9, "d070": 13.1, "w060": "中位数", "w070": "中位数", "mtotal": 24, "total": 24, "rounds": 0.9, "n060": 3, "n070": 2},
    {"fabric": "ZJM0411A", "shade": "P205142_01", "color": "深啡NÂU ĐẬM", "d060": 12.5, "d070": 14.7, "w060": "中位数", "w070": "中位数", "mtotal": 27.2, "total": 27.2, "rounds": 0.7, "n060": 2, "n070": 2},

    // ---- ZJS0032A (29) ----
    {"fabric": "ZJS0032A", "shade": "P147436_93", "color": "黑 MAU DEN", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P190135_02", "color": "黑 MÀU ĐEN", "d060": 8.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.1, "total": 8.1, "rounds": 2.8, "n060": 3, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207209_01", "color": "淡米白MÀU TR?NG NGÀ", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207211_01", "color": "象牙色 TRẮNG NGÀ", "d060": 13.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.4, "total": 13.4, "rounds": 1.6, "n060": 2, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207212_01", "color": "迷人粉 HỒNG", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 3, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207213_01", "color": "淺芥綠 XANH MÙ TẠT NHẠT", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207214_01", "color": "海床綠XANH", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207223_01", "color": "可可棕 MÀU NÂU CA CAO", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207965_01", "color": "深海藍 XANH DUONG", "d060": 11.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.6, "total": 11.6, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207967_01", "color": "薰衣草紫 TÍM OẢI HƯƠNG", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207968_01", "color": "杜鵑 紫 TÍM ĐỖ QUYÊN", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 3, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207969_01", "color": "亮紫紅MÀU TÍM ĐỎ TƯƠI", "d060": 11.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.4, "total": 11.4, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207970_01", "color": "杏黃色 MÀU MƠ", "d060": 10.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.1, "total": 10.1, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207971_01", "color": "磨菇啡 NÂU XÁM NẤM", "d060": 11.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.9, "total": 11.9, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207972_01", "color": "粉藍XANH PHẤN", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207973_01", "color": "油彩藍 XANH MÀU SƠN DẦU", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P207974_01", "color": "夕陽黃VÀNG HOÀNG HÔN", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P208256_01", "color": "冰露水色 MÀU XANH", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P208258_01", "color": "粉天蓝 XANH DA TRỜI", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P208259_01", "color": "鹅卵石色 MÀU SỎI", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P208262_01", "color": "粉紅琵鷺HỒNG CÒ THÌA", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P208263_01", "color": "仙客来粉 HỒNG HOA ANH THẢO", "d060": 14.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.7, "total": 14.7, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210173_01", "color": "番茄红 ĐỎ CÀ CHUA", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210498_01", "color": "海礦藍 XANH MÀU", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 2, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210499_01", "color": "溪水藍SUỐI XANH", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210500_01", "color": "油彩藍 XANH MÀU SƠN DẦU", "d060": 11.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.1, "total": 11.1, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210501_01", "color": "啞海灰MÀU XÁM", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210768_01", "color": "水露灰XÁM NHẠT", "d060": 13, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13, "total": 13, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJS0032A", "shade": "P210969_01", "color": "海水藍 XANH BIỂN", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},

    // ---- ZJS0033A (30) ----
    {"fabric": "ZJS0033A", "shade": "C108088_79", "color": "白TRẮNG", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "C137588_01", "color": "白/TRẮNG", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P147436_93", "color": "黑 MAU DEN", "d060": 9.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.3, "total": 9.3, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P177004_01", "color": "黑色/ MÀU ĐEN", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207209_01", "color": "淡米白MÀU TR?NG NGÀ", "d060": 12.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 3, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207211_01", "color": "象牙色 TRẮNG NGÀ", "d060": 9.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.4, "total": 9.4, "rounds": 2.4, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207212_01", "color": "迷人粉 HỒNG", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207213_01", "color": "淺芥綠 XANH MÙ TẠT NHẠT", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207214_01", "color": "海床綠XANH", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207967_01", "color": "薰衣草紫 TÍM OẢI HƯƠNG", "d060": 12.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.2, "total": 12.2, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207969_01", "color": "亮紫紅MÀU TÍM ĐỎ TƯƠI", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207970_01", "color": "杏黃色 MÀU MƠ", "d060": 9.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.8, "total": 9.8, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207971_01", "color": "磨菇啡 NÂU XÁM NẤM", "d060": 12.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P207974_01", "color": "夕陽黃VÀNG HOÀNG HÔN", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208256_01", "color": "冰露水色 MÀU XANH", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208257_01", "color": "水木蓝 MÀU XANH", "d060": 9.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.6, "total": 9.6, "rounds": 2.4, "n060": 2, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208259_01", "color": "鹅卵石色 MÀU SỎI", "d060": 14.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.2, "total": 14.2, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208260_01", "color": "沙青色 LỤC CÁT", "d060": 12.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.9, "total": 12.9, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208261_01", "color": "青芥黄色 VÀNG WASABI", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 2, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208262_01", "color": "粉紅琵鷺HỒNG CÒ THÌA", "d060": 11, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11, "total": 11, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208263_01", "color": "仙客来粉 HỒNG HOA ANH THẢO", "d060": 12.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P208264_01", "color": "天堂粉紅HỒNG THIÊN ĐƯỜNG", "d060": 13.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.5, "total": 13.5, "rounds": 1.6, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210173_01", "color": "番茄红 ĐỎ CÀ CHUA", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210498_01", "color": "海礦藍 XANH MÀU", "d060": 10.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.5, "total": 10.5, "rounds": 2.1, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210499_01", "color": "溪水藍SUỐI XANH", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210500_01", "color": "油彩藍 XANH MÀU SƠN DẦU", "d060": 10.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.4, "total": 10.4, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210501_01", "color": "啞海灰MÀU XÁM", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210767_01", "color": "椰殼啡MÀU NÂU VỎ DỪA", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210768_01", "color": "水露灰XÁM NHẠT", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZJS0033A", "shade": "P210969_01", "color": "海水藍 XANH BIỂN", "d060": 10.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.3, "total": 10.3, "rounds": 2.2, "n060": 1, "n070": null},

    // ---- ZN01527A (8) ----
    {"fabric": "ZN01527A", "shade": "P04R258_30", "color": "黑 MÀU ĐEN", "d060": 6.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.8, "total": 6.8, "rounds": 3.4, "n060": 2, "n070": null},
    {"fabric": "ZN01527A", "shade": "P203757_01", "color": "米白TRẮNG NHẠT", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 1, "n070": null},
    {"fabric": "ZN01527A", "shade": "P203761_01", "color": "深藍XANH ĐẬM", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZN01527A", "shade": "P203763_01", "color": "蛋黃LÒNG ĐỎ TRỨNG", "d060": 7.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.6, "total": 7.6, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZN01527A", "shade": "P203764_01", "color": "粉紅 MAU HONG", "d060": 7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7, "total": 7, "rounds": 3.3, "n060": 1, "n070": null},
    {"fabric": "ZN01527A", "shade": "P203766_01", "color": "酒紅RƯỢU VANG ĐỎ", "d060": 8.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.3, "total": 8.3, "rounds": 2.7, "n060": 2, "n070": null},
    {"fabric": "ZN01527A", "shade": "P204257_01", "color": "淺藍XANH NHẠT", "d060": 8.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.2, "total": 8.2, "rounds": 2.8, "n060": 1, "n070": null},
    {"fabric": "ZN01527A", "shade": "P204258_01", "color": "暗藍MÀU XANH ĐẬM", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 1, "n070": null},

    // ---- ZN02267A (2) ----
    {"fabric": "ZN02267A", "shade": "C137014_22", "color": "白 TRẮNG", "d060": 4.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.9, "total": 4.9, "rounds": 4.7, "n060": 3, "n070": null},
    {"fabric": "ZN02267A", "shade": "P207256_01", "color": "夜寶藍 XANH SAPPHIRE ĐẬM", "d060": 8.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.9, "total": 8.9, "rounds": 2.5, "n060": 2, "n070": null},

    // ---- ZN02320A (2) ----
    {"fabric": "ZN02320A", "shade": "P04A120_62", "color": "宝蓝/MÀU XANH NGỌC BÍCH", "d060": 7.4, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 14.8, "total": 14.8, "rounds": 1.5, "n060": 1, "n070": 1},
    {"fabric": "ZN02320A", "shade": "P182262_01", "color": "黑/MÀU ĐEN", "d060": 6.4, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 13.8, "total": 13.8, "rounds": 1.6, "n060": 3, "n070": 2},

    // ---- ZR00859A (11) ----
    {"fabric": "ZR00859A", "shade": "C189227_04", "color": "白 MAU TRANG", "d060": 4.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 4.2, "total": 4.2, "rounds": 5.6, "n060": 2, "n070": null},
    {"fabric": "ZR00859A", "shade": "P189640_03", "color": "寶藍ĐÁ SAPPHIRE", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 2, "n070": null},
    {"fabric": "ZR00859A", "shade": "P197330_02", "color": "黑MÀU ĐEN", "d060": 7.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.9, "total": 7.9, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "ZR00859A", "shade": "P204606_02", "color": "石杏MƠ ĐÁ", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P204608_02", "color": "灰藍 XÁM XANH", "d060": 9.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.1, "total": 9.1, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P205078_02", "color": "灰綠 MÀU XANH XÁM", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P206493_02", "color": "棕啡NÂU", "d060": 12.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P206498_02", "color": "淺灰藍XÁM XANH", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P206859_02", "color": "銹色 MÀU GI SÉT", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P206860_03", "color": "欖綠XANH Ô LIU", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR00859A", "shade": "P206863_02", "color": "石杏 MÀU MO", "d060": 7.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.4, "total": 7.4, "rounds": 3.1, "n060": 1, "n070": null},

    // ---- ZR01082A (19) ----
    {"fabric": "ZR01082A", "shade": "C189600_01", "color": "漂白 - MÀU TRẮNG", "d060": 6.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.7, "total": 6.7, "rounds": 3.4, "n060": 2, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206522_01", "color": "浅粉红- MÀU HỒNG NHẠT", "d060": 12, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12, "total": 12, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206524_01", "color": "抹茶 - MÀU XANH LÁ NHẠT", "d060": 12.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.6, "total": 12.6, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206525_01", "color": "棕色-MÀU NÂU", "d060": 14.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 14.3, "total": 14.3, "rounds": 1.5, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206526_01", "color": "水蓝-MÀU XANH THAN", "d060": 7.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.7, "total": 7.7, "rounds": 3, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206527_01", "color": "宝蓝- MÀU NGỌC BÍCH", "d060": 12.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.7, "total": 12.7, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206528_01", "color": "黑色/ĐEN", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206622_01", "color": "大红 - ĐỎ  TƯƠI", "d060": 11.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.7, "total": 11.7, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206713_01", "color": "米白 - TRẮNG NGÀ", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206714_01", "color": "暗綠 - XANH LÁ CÂY ĐẬM", "d060": 13.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.2, "total": 13.2, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206715_01", "color": "米色 - MÀU BE", "d060": 9.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.2, "total": 9.2, "rounds": 2.5, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206716_01", "color": "寶藍 - XANH LAM ĐẬM", "d060": 12.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.8, "total": 12.8, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206717_01", "color": "米白 - TRẮNG NGÀ", "d060": 10.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.2, "total": 10.2, "rounds": 2.2, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206718_01", "color": "浅黄- VÀNG NHẠT", "d060": 9.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.7, "total": 9.7, "rounds": 2.3, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206719_01", "color": "寶藍 - XANH LAM ĐẬM", "d060": 12.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.4, "total": 12.4, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206721_01", "color": "寶藍 - XANH LAM ĐẬM", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206722_01", "color": "粉红 - HỒNG", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206723_01", "color": "淡粉紅 - HỒNG NHẠT", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR01082A", "shade": "P206724_01", "color": "酒紅 - ĐỎ TÍA", "d060": 13, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13, "total": 13, "rounds": 1.7, "n060": 1, "n070": null},

    // ---- ZR02958A (1) ----
    {"fabric": "ZR02958A", "shade": "P152575_51", "color": "黑 MAU DEN", "d060": 9.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 9.9, "total": 9.9, "rounds": 2.3, "n060": 1, "n070": null},

    // ---- ZR03463A (21) ----
    {"fabric": "ZR03463A", "shade": "P119193_03", "color": "暗紫 TÍM ĐẬM", "d060": 13.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 3, "n070": null},
    {"fabric": "ZR03463A", "shade": "P119197_06", "color": "淺膚DA SÁNG", "d060": 12.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.5, "total": 12.5, "rounds": 1.8, "n060": 4, "n070": null},
    {"fabric": "ZR03463A", "shade": "P120463_16", "color": "黑 MÀU ĐEN", "d060": 11.2, "d070": null, "w060": "P80", "w070": null, "mtotal": 10.3, "total": 11.2, "rounds": 2, "n060": 67, "n070": null},
    {"fabric": "ZR03463A", "shade": "P123113_18", "color": "寶藍 MÀU XANH", "d060": 11.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 11.1, "total": 11.8, "rounds": 1.9, "n060": 20, "n070": null},
    {"fabric": "ZR03463A", "shade": "P137519_05", "color": "玫紅 ĐỎ HỒNG", "d060": 7.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.8, "total": 7.8, "rounds": 2.9, "n060": 2, "n070": null},
    {"fabric": "ZR03463A", "shade": "P137520_06", "color": "天藍 XANH DA TRỜI", "d060": 13.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 13.2, "total": 13.2, "rounds": 1.7, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P138555_04", "color": "淺肉  MÀU DA NHẠT", "d060": 11.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.3, "total": 11.3, "rounds": 2, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P138562_02", "color": "暗金黃VÀNG SẪM", "d060": 10.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.6, "total": 10.6, "rounds": 2.1, "n060": 3, "n070": null},
    {"fabric": "ZR03463A", "shade": "P155137_08", "color": "青檸黃 VÀNG CHANH", "d060": 11.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.5, "total": 11.5, "rounds": 1.9, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P155175_09", "color": "深啡NÂU ĐẬM", "d060": 15.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.2, "total": 15.2, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P157333_03", "color": "深草綠MÀU XANH LÁ CÂY ĐẬM", "d060": 15.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.1, "total": 15.1, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P157464_03", "color": "淺杏MÀU MƠ NHẠT", "d060": 12.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 9, "n070": null},
    {"fabric": "ZR03463A", "shade": "P157466_02", "color": "褐色MÀU NÂU", "d060": 13, "d070": null, "w060": "P80", "w070": null, "mtotal": 12.6, "total": 13, "rounds": 1.7, "n060": 11, "n070": null},
    {"fabric": "ZR03463A", "shade": "P157468_02", "color": "淤紅 MÀU HỒNG TÍM", "d060": 11.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.8, "total": 11.8, "rounds": 1.9, "n060": 2, "n070": null},
    {"fabric": "ZR03463A", "shade": "P157469_02", "color": "灰藍綠 XÁM XANH LAM LỤC", "d060": 12.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 12.3, "total": 12.3, "rounds": 1.8, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P160084_06", "color": "淺紫 MAU TIM NHTAT", "d060": 10.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.7, "total": 10.7, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZR03463A", "shade": "P182487_02", "color": "深湖綠 XANH HỒ SẪM", "d060": 15.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 15.8, "total": 15.8, "rounds": 1.4, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P182491_03", "color": "紫藍 TÍM LAM", "d060": 10.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.8, "total": 10.8, "rounds": 2.1, "n060": 2, "n070": null},
    {"fabric": "ZR03463A", "shade": "P182509_03", "color": "鮮紅MÀU ĐỎ TƯƠI", "d060": 17.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 17.1, "total": 17.1, "rounds": 1.3, "n060": 1, "n070": null},
    {"fabric": "ZR03463A", "shade": "P182641_03", "color": "酒紫紅 ĐỎ RƯỢU VANG TÍM", "d060": 11.2, "d070": null, "w060": "中位数", "w070": null, "mtotal": 11.2, "total": 11.2, "rounds": 2, "n060": 3, "n070": null},
    {"fabric": "ZR03463A", "shade": "P188844_01", "color": "暗橙  CAM ĐẬM", "d060": 10.9, "d070": null, "w060": "中位数", "w070": null, "mtotal": 10.9, "total": 10.9, "rounds": 2.1, "n060": 1, "n070": null},

    // ---- ZR03466A (1) ----
    {"fabric": "ZR03466A", "shade": "C137711_12", "color": "白  MÀU TRẮNG", "d060": 10.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 7.4, "total": 10.1, "rounds": 2.2, "n060": 28, "n070": null},

    // ---- ZRP0012A (2) ----
    {"fabric": "ZRP0012A", "shade": "P185418_02", "color": "米白/ TRẮNG GẠO", "d060": 6.6, "d070": 6.5, "w060": "中位数", "w070": "中位数", "mtotal": 13.1, "total": 13.1, "rounds": 1.7, "n060": 3, "n070": 3},
    {"fabric": "ZRP0012A", "shade": "P185419_02", "color": "黑/ ĐEN", "d060": 6.4, "d070": 9.6, "w060": "中位数", "w070": "中位数", "mtotal": 16, "total": 16, "rounds": 1.4, "n060": 3, "n070": 4},

    // ---- ZRP0014A (3) ----
    {"fabric": "ZRP0014A", "shade": "C137396_62", "color": "白/MÀU TRẮNG", "d060": 6.1, "d070": null, "w060": "P80", "w070": null, "mtotal": 5.8, "total": 6.1, "rounds": 3.8, "n060": 13, "n070": null},
    {"fabric": "ZRP0014A", "shade": "P164808_19", "color": "寶藍/NAVY", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 5, "n070": null},
    {"fabric": "ZRP0014A", "shade": "P164809_45", "color": "黑/MÀU ÐEN", "d060": 8.8, "d070": null, "w060": "P80", "w070": null, "mtotal": 8.3, "total": 8.8, "rounds": 2.6, "n060": 16, "n070": null},

    // ---- ZRP0026A (1) ----
    {"fabric": "ZRP0026A", "shade": "P192826_06", "color": "花灰/ GRAY", "d060": 6.3, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.3, "total": 6.3, "rounds": 3.7, "n060": 2, "n070": null},

    // ---- ZRP0030A (1) ----
    {"fabric": "ZRP0030A", "shade": "P103652_70", "color": "花灰藍/MÀU XÁM XANH", "d060": 8.7, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.7, "total": 8.7, "rounds": 2.6, "n060": 3, "n070": null},

    // ---- ZRP0033A (1) ----
    {"fabric": "ZRP0033A", "shade": "P190484_22", "color": "花灰. MÀU XÁM", "d060": 5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5, "total": 5, "rounds": 4.7, "n060": 1, "n070": null},

    // ---- ZRP0034A (2) ----
    {"fabric": "ZRP0034A", "shade": "P172551_03", "color": "暗酒紅 MAU DO RUOU", "d060": 7.1, "d070": 9.2, "w060": "中位数", "w070": "中位数", "mtotal": 16.3, "total": 16.3, "rounds": 1.3, "n060": 1, "n070": 1},
    {"fabric": "ZRP0034A", "shade": "P185418_02", "color": "米白/ TRẮNG GẠO", "d060": 4.7, "d070": 7.4, "w060": "中位数", "w070": "中位数", "mtotal": 12.1, "total": 12.1, "rounds": 1.8, "n060": 1, "n070": 2},

    // ---- ZRP0035A (1) ----
    {"fabric": "ZRP0035A", "shade": "C137396_72", "color": "白 MAU TRANG", "d060": 5.9, "d070": null, "w060": "P80", "w070": null, "mtotal": 5.6, "total": 5.9, "rounds": 3.9, "n060": 17, "n070": null},

    // ---- ZRP0037A (3) ----
    {"fabric": "ZRP0037A", "shade": "C137396_84", "color": "白TRẮNG", "d060": 5.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 5.8, "total": 5.8, "rounds": 4, "n060": 5, "n070": null},
    {"fabric": "ZRP0037A", "shade": "P164808_19", "color": "寶藍/NAVY", "d060": 8.8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8.8, "total": 8.8, "rounds": 2.6, "n060": 2, "n070": null},
    {"fabric": "ZRP0037A", "shade": "P164809_77", "color": "黑 MÀU ĐEN", "d060": 8, "d070": null, "w060": "中位数", "w070": null, "mtotal": 8, "total": 8, "rounds": 2.9, "n060": 5, "n070": null},

    // ---- ZRP0038A (1) ----
    {"fabric": "ZRP0038A", "shade": "P103652_73", "color": "花灰藍 XÁM HOA XANH", "d060": 8.8, "d070": 6.1, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 2, "n070": 1},

    // ---- ZRT0050A (1) ----
    {"fabric": "ZRT0050A", "shade": "P189640_03", "color": "寶藍ĐÁ SAPPHIRE", "d060": 7.5, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.5, "total": 7.5, "rounds": 3.1, "n060": 1, "n070": null},

    // ---- ZRT0336A (1) ----
    {"fabric": "ZRT0336A", "shade": "P189204_11", "color": "黑 MAU DEN", "d060": 7.1, "d070": null, "w060": "中位数", "w070": null, "mtotal": 7.1, "total": 7.1, "rounds": 3.2, "n060": 1, "n070": null},

    // ---- ZS00399A (1) ----
    {"fabric": "ZS00399A", "shade": "P125019_01", "color": "黑 MAU DEN", "d060": 7.3, "d070": 7.6, "w060": "中位数", "w070": "中位数", "mtotal": 14.9, "total": 14.9, "rounds": 1.5, "n060": 1, "n070": 1},

    // ---- ZS02534A (1) ----
    {"fabric": "ZS02534A", "shade": "P211182_01", "color": "浅渌/LIGHT GREEN", "d060": 6.6, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.6, "total": 6.6, "rounds": 3.5, "n060": 1, "n070": null},

    // ---- ZS02536A (1) ----
    {"fabric": "ZS02536A", "shade": "P205864_01", "color": "黑ĐEN", "d060": 6.4, "d070": null, "w060": "中位数", "w070": null, "mtotal": 6.4, "total": 6.4, "rounds": 3.6, "n060": 1, "n070": null}
  ]
};
