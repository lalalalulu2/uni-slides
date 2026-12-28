# 高校真实模板支持矩阵（共 152 所：985 / 211 / 双一流 / 特色名校 / 港澳名校）

> 本表由 [`scripts/generate_universities_doc.py`](../scripts/generate_universities_doc.py) 根据 [`catalog.json`](../skills/uni-slides/templates/catalog.json) 自动生成，请勿手改；CI 会用 `--check` 校验同步。

## 覆盖率总览

| 格式 | 覆盖校数 | 说明 |
| --- | --- | --- |
| **PPTX / POTX** | **114 / 152（75.0%）** | 985 达 **37/39（94.9%）**，港澳名校 6/8 |
| **HTML (Marp)** | **115 / 152（75.7%）** | 其中 **15** 所为原生 Marp 主题，其余由真实 PPTX 的校徽/底图/校色派生 |
| **LaTeX (Beamer)** | **93 / 152（61.2%）** | 完整 Beamer 主题 86 所 + 仅配色/校徽包 7 所；985 为 39/39，港澳 7/8 |

图例：✅ 直接复用真实模板 · 🟡 派生/仅配色（版式由 uni-slides 生成，`build_report.json` 中 `fidelity` 会如实标注）· ⚪ 需用户提供

💡 标注 `需首次发模板 (--save-school)` 的高校为校内网/SSO/WAF 门禁分发；只需把本校 `.pptx` 发给 Agent 一次即可永久缓存至 `~/.cache/uni-slides/`（同时解锁 PPTX 与派生 HTML），也欢迎通过 [模板提交 Issue](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml) 共建！

## 一、985 工程高校（39 所）

| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 清华大学 | `thu` | ✅ [`atomiechen/THU-PPT-Theme`](https://github.com/atomiechen/THU-PPT-Theme) | ✅ 原生 Marp ([`chenyang1999/Marp_theme_for_THUslides`](https://github.com/chenyang1999/Marp_theme_for_THUslides)) | ✅ [`tuna/THU-Beamer-Theme`](https://github.com/tuna/THU-Beamer-Theme) |
| 北京大学 | `pku` | ✅ [`PKUMichael/pku-academic-ppt`](https://github.com/PKUMichael/pku-academic-ppt) | ✅ 原生 Marp ([`duhaode520/marp-theme-PKU`](https://github.com/duhaode520/marp-theme-PKU)) | ✅ [`inFaaa/PKU-Beamer-Theme`](https://github.com/inFaaa/PKU-Beamer-Theme) |
| 中国人民大学 | `ruc` | ✅ [官网直链 (`jiaowu.ruc.edu.cn`)](http://jiaowu.ruc.edu.cn/docs/2024-03/a9ec89a1c1214ae7a260f1039a8e35e3.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Master-cai/RUC_beamer_template`](https://github.com/Master-cai/RUC_beamer_template) |
| 北京航空航天大学 | `buaa` | ✅ [`you-kunpeng/beihang-deck`](https://github.com/you-kunpeng/beihang-deck) | ✅ 原生 Marp ([`Lincest/BUAA-Marp-Theme`](https://github.com/Lincest/BUAA-Marp-Theme)) | ✅ [`Htallone/beamerBUAA`](https://github.com/Htallone/beamerBUAA) |
| 北京理工大学 | `bit` | ✅ [`luoming483/BIT_group_meeting_report`](https://github.com/luoming483/BIT_group_meeting_report) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `BIT`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 中国农业大学 | `cau` | ✅ [官网直链 (`cast1.cau.edu.cn`)](https://cast1.cau.edu.cn/module/download/downfile.jsp?classid=0&filename=ef3cb2cb36a54ef5837b3587faac968d.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`liyizenb/CAU-Beamer`](https://github.com/liyizenb/CAU-Beamer) |
| 北京师范大学 | `bnu` | ✅ [官网直链 (`kydtl.bnu.edu.cn`)](https://kydtl.bnu.edu.cn/docs/2023-05/dac49c3f29ed4104a6fe4a729f4a09d6.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `BNU`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 中央民族大学 | `muc` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `MUC`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 南开大学 | `nku` | ✅ [`ZhihaoLee123/NKU_PPT_template`](https://github.com/ZhihaoLee123/NKU_PPT_template) | ✅ 原生 Marp ([`Tseing/Marp-Theme-NKU`](https://github.com/Tseing/Marp-Theme-NKU)) | ✅ [`Hughshine/nku-beamer`](https://github.com/Hughshine/nku-beamer) |
| 天津大学 | `tju` | ✅ [官网直链 (`me.tju.edu.cn`)](https://me.tju.edu.cn/virtual_attach_file.vsb?afc=AozA1fL4-iUz9YLm7VfnNnRLNlsUmlNiMRVkLRfVozAVLN70gihFp2hmCIa0n1hRMkhfnSy8MRMkM8n2MN-aLmMkL8n7MRlsMmGaozT7MRnFU8CsMzlYM7WFMmVfMRGJ_tTao4OYLR7DLRNYLmGbL49aoVy4LmGJ_tTao4x8qjrxQShXptQ0g47ZL4G0LzlYMz7JqdTnx&oid=2089010013&tid=1830&nid=15251&e=.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`iLGZH-y/TJU-Beamer-Template`](https://github.com/iLGZH-y/TJU-Beamer-Template) |
| 大连理工大学 | `dlut` | ✅ [`zzzkkkk97/DLUT_PPT_Template_v1`](https://github.com/zzzkkkk97/DLUT_PPT_Template_v1) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`zijian04/DUT-beamer`](https://github.com/zijian04/DUT-beamer) |
| 东北大学 | `neu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`zhouyanasd/NEU-Beamer-Slide`](https://github.com/zhouyanasd/NEU-Beamer-Slide) |
| 吉林大学 | `jlu` | ✅ [`SeleneStar/Jilin-University-PPT-Template`](https://github.com/SeleneStar/Jilin-University-PPT-Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`GEOR-TS/JLU-beamer-template`](https://github.com/GEOR-TS/JLU-beamer-template) |
| 哈尔滨工业大学 | `hit` | ✅ [`huyingjiao/HIT-PPT-Theme`](https://github.com/huyingjiao/HIT-PPT-Theme) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`hithesis/HITBeamer`](https://github.com/hithesis/HITBeamer) |
| 复旦大学 | `fdu` | ✅ [复旦蓝白通栏答辩版（28页）](https://github.com/lalalalulu2/uni-slides/releases/download/template-assets/fdu_blue_defense.pptx)；另含可选：`--variant campus_photo` (校园实景大图版) | ✅ 原生 Marp ([`openFudan/Marp-Theme-FDU`](https://github.com/openFudan/Marp-Theme-FDU)) | ✅ [`chenyadong1101/Fudan-beamer`](https://github.com/chenyadong1101/Fudan-beamer) |
| 同济大学 | `tongji` | ✅ [`CFinTech/TJCS-Slides`](https://github.com/CFinTech/TJCS-Slides) | ✅ 原生 Marp ([`5h1nnN/marp-theme-tongji`](https://github.com/5h1nnN/marp-theme-tongji)) | ✅ [`TransportX-Lab/tongji-beamer-ppt-template`](https://github.com/TransportX-Lab/tongji-beamer-ppt-template) |
| 上海交通大学 | `sjtu` | ✅ [`ACTAshui/sjtu-ppt-template-skill`](https://github.com/ACTAshui/sjtu-ppt-template-skill) | ✅ 原生 Marp ([`LeiGuo0812/Marp_SJTU_theme`](https://github.com/LeiGuo0812/Marp_SJTU_theme)) | ✅ [`sjtug/SJTUBeamer`](https://github.com/sjtug/SJTUBeamer) |
| 华东师范大学 | `ecnu` | ✅ [`HFY-aa/ecnu-ppt-style`](https://github.com/HFY-aa/ecnu-ppt-style) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `ECNU`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 南京大学 | `nju` | ✅ [官网直链 (`eng.nju.edu.cn`)](https://eng.nju.edu.cn/_upload/article/files/6a/41/2eaa1f0d48e387b804d5e9e336c4/3b99de80-ad97-4ac0-817d-84332dc89507.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`shenbo1264/nju-beamer-templates`](https://github.com/shenbo1264/nju-beamer-templates) |
| 东南大学 | `seu` | ✅ [`eshoyuan/SEU_Beamer_Template_Latex`](https://github.com/eshoyuan/SEU_Beamer_Template_Latex) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`TouchFishPioneer/SEU-Beamer-Slide`](https://github.com/TouchFishPioneer/SEU-Beamer-Slide) |
| 浙江大学 | `zju` | ✅ [`zhxry/ZJU_Slide`](https://github.com/zhxry/ZJU_Slide) | ✅ 原生 Marp ([`zhaoluting/marp-themes`](https://github.com/zhaoluting/marp-themes)) | ✅ [`qychen2001/ZJU-Beamer-Template`](https://github.com/qychen2001/ZJU-Beamer-Template) |
| 中国科学技术大学 | `ustc` | ✅ [`zsc58/ustc-ppt-template`](https://github.com/zsc58/ustc-ppt-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ustctug/ustcbeamer`](https://github.com/ustctug/ustcbeamer) |
| 厦门大学 | `xmu` | ✅ [`Toby-Tao/xmu-ppt`](https://github.com/Toby-Tao/xmu-ppt) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`iceduu/xmu-beamer`](https://github.com/iceduu/xmu-beamer) |
| 山东大学 | `sdu` | ✅ [官网直链 (`www.bms.sdu.edu.cn`)](https://www.bms.sdu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1396354819&wbfileid=3060934) | ✅ 原生 Marp ([`szw0407/Marp-Theme-For-SDU`](https://github.com/szw0407/Marp-Theme-For-SDU)) | ✅ [`ShinoharaHaruna/SDU-Beamer-Theme`](https://github.com/ShinoharaHaruna/SDU-Beamer-Theme) |
| 中国海洋大学 | `ouc` | ✅ [官网直链 (`coas.ouc.edu.cn`)](http://coas.ouc.edu.cn/_upload/article/files/68/29/9b711bc746f0b0f55bf0d0fbe2b6/c4df1f56-9ffa-419f-a030-c37dc72a6fde.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`jami-yu/OUC-beamer-template`](https://github.com/jami-yu/OUC-beamer-template) |
| 武汉大学 | `whu` | ✅ [`roll-jie/WHU_THESIS`](https://github.com/roll-jie/WHU_THESIS) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`xinchen13/WHU-Beamer-Theme`](https://github.com/xinchen13/WHU-Beamer-Theme) |
| 华中科技大学 | `hust` | ✅ [`Nuyoahwjl/HUST-CS`](https://github.com/Nuyoahwjl/HUST-CS) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`fusang991/hust-beamer`](https://github.com/fusang991/hust-beamer) |
| 湖南大学 | `hnu` | ✅ [`Prayer-L-2008/hnu-class-ppt`](https://github.com/Prayer-L-2008/hnu-class-ppt) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`zyh-hnu/HNU-Beamer-Template`](https://github.com/zyh-hnu/HNU-Beamer-Template) |
| 中南大学 | `csu` | ✅ [`Jinyong-Li/CSU-Courses`](https://github.com/Jinyong-Li/CSU-Courses) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `CSU`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 国防科技大学 | `nudt` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | 🟡 仅配色+校徽 ([University_Beamer_Collection `NUDT`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 中山大学 | `sysu` | ✅ [`sysuexam/SYSU-PPT`](https://github.com/sysuexam/SYSU-PPT) | ✅ 原生 Marp ([`cherryamme/Marp-theme_SYSU`](https://github.com/cherryamme/Marp-theme_SYSU)) | ✅ [`LulietLyan/SYSU-Beamer`](https://github.com/LulietLyan/SYSU-Beamer) |
| 华南理工大学 | `scut` | ✅ [`MikeHuang2000/SCUT-PPT-Template-HMK`](https://github.com/MikeHuang2000/SCUT-PPT-Template-HMK) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`wanglh03/SCUT-Beamer-Theme`](https://github.com/wanglh03/SCUT-Beamer-Theme) |
| 四川大学 | `scu` | ✅ [`NING0121/SCU_PPT_template`](https://github.com/NING0121/SCU_PPT_template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`FvNCCR228/SCU-Beamer-Theme`](https://github.com/FvNCCR228/SCU-Beamer-Theme) |
| 电子科技大学 | `uestc` | ✅ [`pyzw618/uestc-create`](https://github.com/pyzw618/uestc-create) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`wangzhengren/UESTC_Beamer`](https://github.com/wangzhengren/UESTC_Beamer) |
| 重庆大学 | `cqu` | ✅ [公开直链 (`github.com`)](https://github.com/Zhaoyihang-PRC/cqu-ppt-skill/releases/download/v1.1.0/CQU-PPT-Skill-LayoutOnly-Windows-v1.1.0.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Will-hxw/CQU-Beamer-LaTeXPPT`](https://github.com/Will-hxw/CQU-Beamer-LaTeXPPT) |
| 西安交通大学 | `xjtu` | ✅ [`hongzhuan/XJTU-PPT-template`](https://github.com/hongzhuan/XJTU-PPT-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`yeliqin666/xjtu-slide-latex-template`](https://github.com/yeliqin666/xjtu-slide-latex-template) |
| 西北工业大学 | `nwpu` | ✅ [`Drunk-guardian/Nwpu-Ppt`](https://github.com/Drunk-guardian/Nwpu-Ppt) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ruiguoz/NWPU-BEAMER`](https://github.com/ruiguoz/NWPU-BEAMER) |
| 西北农林科技大学 | `nwafu` | ✅ [官网直链 (`xj.nwafu.edu.cn`)](https://xj.nwafu.edu.cn/docs/2025-12/9b5b2fdc1a4940abb265a50f6a350bbc.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `NWAFU`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 兰州大学 | `lzu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Monika-shipship/Elegant-LZU-beamer`](https://github.com/Monika-shipship/Elegant-LZU-beamer) |

## 二、中国科学院大学（1 所）

| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 中国科学院大学 | `ucas` | ✅ [`Kyushh0521/UCAS_PPT`](https://github.com/Kyushh0521/UCAS_PPT) | ✅ 原生 Marp ([`szw0407/Marp-Theme-for-UCAS`](https://github.com/szw0407/Marp-Theme-for-UCAS)) | ✅ [`zondie17/UCAS_Beamer`](https://github.com/zondie17/UCAS_Beamer) |

## 三、港澳顶尖名校（8 所）

| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 香港大学 | `hku` | ✅ [`ZiliangMiao/HKU_PPT_Template`](https://github.com/ZiliangMiao/HKU_PPT_Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`rqhu1995/hku-beamer-theme`](https://github.com/rqhu1995/hku-beamer-theme) |
| 香港中文大学 | `cuhk` | ✅ [`Nekoion/CUHK_PPT_Template`](https://github.com/Nekoion/CUHK_PPT_Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`yuehaowang/CUHK-Beamer-Template`](https://github.com/yuehaowang/CUHK-Beamer-Template) |
| 香港科技大学 | `hkust` | 需首次发模板 (`--save-school`) | ✅ 原生 Marp ([`Tonanguyxiro/HKUST-GZ_Marpit_Template`](https://github.com/Tonanguyxiro/HKUST-GZ_Marpit_Template)) | ✅ [`Liu-KM/hkust-beamer-template`](https://github.com/Liu-KM/hkust-beamer-template) |
| 香港理工大学 | `polyu` | ✅ [`quietkernellatent-node/polyu-presentation-powerpoint-template`](https://github.com/quietkernellatent-node/polyu-presentation-powerpoint-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`wurahara/PolyU-Beamer-Slides`](https://github.com/wurahara/PolyU-Beamer-Slides) |
| 香港城市大学 | `cityu` | ✅ [`caomingqi404-bit/cityu-presentation-style`](https://github.com/caomingqi404-bit/cityu-presentation-style) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`inscripoem/cityu-beamer`](https://github.com/inscripoem/cityu-beamer) |
| 香港浸会大学 | `hkbu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Extious/HKBU-presentation-Beamer`](https://github.com/Extious/HKBU-presentation-Beamer) |
| 澳门大学 | `um` | ✅ [`ArMiku/latex-UM-template`](https://github.com/ArMiku/latex-UM-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`dainachiba/MacauMetropolis`](https://github.com/dainachiba/MacauMetropolis) |
| 澳门科技大学 | `must` | ✅ [官网直链 (`www.must.edu.mo`)](https://www.must.edu.mo/images/FHTM/files/FHTM_PPT_Template_2023.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |

## 四、双一流（非 211）高热度高校（16 所）

| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 南方科技大学 | `sustech` | ✅ [`OSC-SUSTech/PPT-Templates`](https://github.com/OSC-SUSTech/PPT-Templates) | ✅ 原生 Marp ([`syw-robotics/sustech-academic-marp-theme`](https://github.com/syw-robotics/sustech-academic-marp-theme)) | ✅ [`RadarSun/SUSTech-Beamer-Theme`](https://github.com/RadarSun/SUSTech-Beamer-Theme) |
| 上海科技大学 | `shanghaitech` | ✅ [`HypoxanthineOvO/SHTU-PPT-Template`](https://github.com/HypoxanthineOvO/SHTU-PPT-Template) | ✅ 原生 Marp ([`Heaticy/vsp-marp`](https://github.com/Heaticy/vsp-marp)) | ✅ [`lwDavid/ShanghaiTech-Beamer-Theme`](https://github.com/lwDavid/ShanghaiTech-Beamer-Theme) |
| 南京邮电大学 | `njupt` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`xinyuz8270/NJUPT-Beamer-Theme`](https://github.com/xinyuz8270/NJUPT-Beamer-Theme) |
| 南京信息工程大学 | `nuist` | ✅ [`c18556210950-art/nuist-ppt-skill`](https://github.com/c18556210950-art/nuist-ppt-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Eachann13/NUIST_beamer_template`](https://github.com/Eachann13/NUIST_beamer_template) |
| 宁波大学 | `nbu` | ✅ [公开直链 (`dubisheng.com`)](http://dubisheng.com/www/nbu/NBUtemplatePPT.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 河南大学 | `henu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 山西大学 | `sxu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 湘潭大学 | `xtu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`jasper430426/XTU_BEAMER`](https://github.com/jasper430426/XTU_BEAMER) |
| 华南农业大学 | `scau` | ✅ [官网直链 (`metc.scau.edu.cn`)](https://metc.scau.edu.cn/_upload/article/files/d4/58/77b08b754ab1abbd64d5614e16e3/95a3fc2e-627c-48b2-a958-e795e7dd4262.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 首都师范大学 | `cnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`bhadreshln1014/wn_project`](https://github.com/bhadreshln1014/wn_project) |
| 外交学院 | `cfau` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 西南石油大学 | `swpu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`befeng/swpu_beamer`](https://github.com/befeng/swpu_beamer) |
| 成都理工大学 | `cdut` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 南京林业大学 | `njfu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`jiangtengkexin/NJFU-Beamer-Theme`](https://github.com/jiangtengkexin/NJFU-Beamer-Theme) |
| 南京医科大学 | `njmu` | ✅ [`18751776273/njmu-medical-ppt-skill`](https://github.com/18751776273/njmu-medical-ppt-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 天津工业大学 | `tiangong` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |

## 五、超人气新型研究型 / 中外合办 / 特色工科名校（12 所）

| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 西湖大学 | `westlake` | ✅ [`52liyitong/Westlake-beamer`](https://github.com/52liyitong/Westlake-beamer) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`zhoubay/WestlakeU-Beamer-Theme`](https://github.com/zhoubay/WestlakeU-Beamer-Theme) |
| 香港中文大学（深圳） | `cuhksz` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`shawkui/CUHK-Shenzhen-Beamer-Template`](https://github.com/shawkui/CUHK-Shenzhen-Beamer-Template) |
| 香港科技大学（广州） | `hkustgz` | ✅ [`HAI-HKUST/HKUST-GZ-Templates-PPT`](https://github.com/HAI-HKUST/HKUST-GZ-Templates-PPT) | ✅ 原生 Marp ([`Tonanguyxiro/HKUST-GZ_Marpit_Template`](https://github.com/Tonanguyxiro/HKUST-GZ_Marpit_Template)) | ✅ [`ruiguoz/HKUSTGZ-BEAMER`](https://github.com/ruiguoz/HKUSTGZ-BEAMER) |
| 深圳大学 | `szu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Donji-zzZ/SZU-beamer-template`](https://github.com/Donji-zzZ/SZU-beamer-template) |
| 西交利物浦大学 | `xjtlu` | ✅ [`sunfanglu/xjtlu-ppt-template-skill`](https://github.com/sunfanglu/xjtlu-ppt-template-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 杭州电子科技大学 | `hdu` | ✅ [`tianshuo886/hdu-ppt-master-templates`](https://github.com/tianshuo886/hdu-ppt-master-templates) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`leozhao2333/HDU-beamer`](https://github.com/leozhao2333/HDU-beamer) |
| 重庆邮电大学 | `cqupt` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`AFelixLiu/cqupt-beamer-template`](https://github.com/AFelixLiu/cqupt-beamer-template) |
| 浙江工业大学 | `zjut` | ✅ [`jasonlius/ZJUT-pptTemplate`](https://github.com/jasonlius/ZJUT-pptTemplate) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 广东工业大学 | `gdut` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`jiahaoli57/GDUT-Beamer-Template`](https://github.com/jiahaoli57/GDUT-Beamer-Template) |
| 江苏大学 | `ujs` | ✅ [官网直链 (`rcb.ujs.edu.cn`)](https://rcb.ujs.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1974918301&wbfileid=C751AE42D645F8A77D1E521D40C6F76C) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`XCMB-haochi/JSU-Beamer-template`](https://github.com/XCMB-haochi/JSU-Beamer-template) |
| 燕山大学 | `ysu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`bahayonghang/academic-writing-skills`](https://github.com/bahayonghang/academic-writing-skills) |
| 北京语言大学 | `blcu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |

## 六、211 工程高校（非 985）（76 所）

| 高校 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 北京交通大学 | `bjtu` | ✅ [`Allenpandas/BJTU-Slides-Template`](https://github.com/Allenpandas/BJTU-Slides-Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Tang1705/BJTU-Beamer`](https://github.com/Tang1705/BJTU-Beamer) |
| 北京工业大学 | `bjut` | ✅ [`bjut-swift/BJUT-PPT-template`](https://github.com/bjut-swift/BJUT-PPT-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 北京科技大学 | `ustb` | ✅ [官网直链 (`info.ustb.edu.cn`)](https://info.ustb.edu.cn/docs/2025-12/dcee89ba478444b39e590057b62f67e4.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ShawniLee/LaTeX-Beamer-USTB`](https://github.com/ShawniLee/LaTeX-Beamer-USTB) |
| 北京化工大学 | `buct` | ✅ [`BUCTBASE/BUCTBASE`](https://github.com/BUCTBASE/BUCTBASE) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Miracle0565/BUCT-Beamer-Theme`](https://github.com/Miracle0565/BUCT-Beamer-Theme) |
| 北京邮电大学 | `bupt` | ✅ [`JiulongWang/BUPTGranguationPowerPointTemplate`](https://github.com/JiulongWang/BUPTGranguationPowerPointTemplate) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`chunkitlau/BUPTBeamerTemplate`](https://github.com/chunkitlau/BUPTBeamerTemplate) |
| 北京林业大学 | `bjfu` | ✅ [`Friedchicken-309/bjfu-meetingppt`](https://github.com/Friedchicken-309/bjfu-meetingppt) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 北京中医药大学 | `bucm` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 北京外国语大学 | `bfsu` | ✅ [官网直链 (`corpus.bfsu.edu.cn`)](https://corpus.bfsu.edu.cn/BFSU_CRG_PPT_template_2022.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 中国传媒大学 | `cuc` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`TheoCUC/Beamer_CUC`](https://github.com/TheoCUC/Beamer_CUC) |
| 中央财经大学 | `cufe` | ✅ [`cufe-courses/CUFE_Courses`](https://github.com/cufe-courses/CUFE_Courses) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 对外经济贸易大学 | `uibe` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 北京体育大学 | `bsu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`tao355667/BSU-Beamer-Theme`](https://github.com/tao355667/BSU-Beamer-Theme) |
| 中央音乐学院 | `ccom` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 中国政法大学 | `cupl` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 华北电力大学 | `ncepu` | ✅ [官网直链 (`electric.ncepu.edu.cn`)](https://electric.ncepu.edu.cn/docs/2026-08/9faea5a8e784453093419e1b9bf7be5e.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`liuzhaoze/NCEPU-beamer-template`](https://github.com/liuzhaoze/NCEPU-beamer-template) |
| 中国矿业大学（北京） | `cumtb` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`JinLingxi/Cumtb-Beamer`](https://github.com/JinLingxi/Cumtb-Beamer) |
| 中国石油大学（北京） | `cupb` | ✅ [官网直链 (`www.cup.edu.cn`)](https://www.cup.edu.cn/mse/docs/2026-10/39287b4727c0447892be8cae31a68f7a.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 中国地质大学（北京） | `cugb` | ✅ [官网直链 (`set.cugb.edu.cn`)](https://set.cugb.edu.cn/upload/resources/file/2021/11/11/184751.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 天津医科大学 | `tmu` | ✅ [官网直链 (`www.tmu.edu.cn`)](https://www.tmu.edu.cn/_upload/article/files/19/30/9bc1a358437a938ec5542d1c7f4b/404abf80-4c0d-48a7-a7d8-35cc37c6b08a.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 河北工业大学 | `hebut` | ✅ [官网直链 (`see.hebut.edu.cn`)](https://see.hebut.edu.cn/docs/2020-03/20200326115735041330.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 太原理工大学 | `tyut` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 内蒙古大学 | `imu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`liudong1999/imu-beamer`](https://github.com/liudong1999/imu-beamer) |
| 辽宁大学 | `lnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 大连海事大学 | `dlmu` | ✅ [官网直链 (`www.dlmu.edu.cn`)](https://www.dlmu.edu.cn/images/17/PPT.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 延边大学 | `ybu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 东北师范大学 | `nenu` | ✅ [官网直链 (`gpes.nenu.edu.cn`)](https://gpes.nenu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1576122342&wbfileid=7F0226882F3EB150F056029FE0D15CE9) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 哈尔滨工程大学 | `hrbeu` | ✅ [`IpinZhu/es-ppt-skill`](https://github.com/IpinZhu/es-ppt-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 东北农业大学 | `neau` | ✅ [官网直链 (`dwkxjsxy.neau.edu.cn`)](https://dwkxjsxy.neau.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1887703825&wbfileid=11911576) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 东北林业大学 | `nefu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 华东理工大学 | `ecust` | ✅ [官网直链 (`bs.ecust.edu.cn`)](https://bs.ecust.edu.cn/api/file/download?fileId=474929766137859&forced=Y) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 东华大学 | `dhu` | ✅ [官网直链 (`www.dhu.edu.cn`)](https://www.dhu.edu.cn/_upload/article/files/34/ab/65a7836c4423902b941c00ac93ce/5609a33b-aae0-4dfc-9526-3f8d81b9ea4f.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`3000ye/dhuBeamer`](https://github.com/3000ye/dhuBeamer) |
| 上海外国语大学 | `sisu` | ✅ [官网直链 (`ohr.shisu.edu.cn`)](https://ohr.shisu.edu.cn/_upload/article/files/37/b3/4fc1332b4fcfa3554477c75c66cd/15378903-4915-415a-8a3c-71a6972fbfb0.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 上海财经大学 | `sufe` | ✅ [官网直链 (`news.sufe.edu.cn`)](https://news.sufe.edu.cn/_upload/article/files/3c/66/5f6a48ef4112b76794629c30ffa1/f084d812-528f-4bde-a61d-f9d2fe63777b.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 上海大学 | `shu` | ✅ [`golitter/shu-beamer-template`](https://github.com/golitter/shu-beamer-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`golitter/shu-beamer-template`](https://github.com/golitter/shu-beamer-template) |
| 海军军医大学 | `smmu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 苏州大学 | `suda` | ✅ [`Wechsels/Full-Guide-of-CCCEMS-Soochow-University`](https://github.com/Wechsels/Full-Guide-of-CCCEMS-Soochow-University) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ymliucs/SUDA-Beamer-Theme`](https://github.com/ymliucs/SUDA-Beamer-Theme) |
| 南京航空航天大学 | `nuaa` | ✅ [官网直链 (`msc.nuaa.edu.cn`)](http://msc.nuaa.edu.cn/_upload/article/files/c3/31/e2ece0d2422e8b9216bdd1115a2a/c8283c8d-30fb-430f-95d7-a08cce18d89c.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 南京理工大学 | `njust` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Andrew5c/NJUST-beamer-LaTeX`](https://github.com/Andrew5c/NJUST-beamer-LaTeX) |
| 中国矿业大学 | `cumt` | ✅ [官网直链 (`siee.cumt.edu.cn`)](https://siee.cumt.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1685124531&wbfileid=17817572) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Richard110206/CUMT-Beamer-Template`](https://github.com/Richard110206/CUMT-Beamer-Template) |
| 河海大学 | `hhu` | ✅ [`Mizera-Mondo/HHU-Slides-Template`](https://github.com/Mizera-Mondo/HHU-Slides-Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 江南大学 | `jiangnan` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 南京农业大学 | `njau` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`saulgoodm9/njau-beamer`](https://github.com/saulgoodm9/njau-beamer) |
| 中国药科大学 | `cpu` | ✅ [官网直链 (`90.cpu.edu.cn`)](https://90.cpu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=2136561208&wbfileid=215B6A9E62434CB1EC85640D7CFC483A) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 南京师范大学 | `njnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 安徽大学 | `ahu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 合肥工业大学 | `hfut` | ✅ [`linmohan00-rgb/hfut-presentation-studio`](https://github.com/linmohan00-rgb/hfut-presentation-studio) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`sxhfut/Beamer-HFUT`](https://github.com/sxhfut/Beamer-HFUT) |
| 福州大学 | `fzu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`yJader/FZU-SINTEF-Beamer-Template`](https://github.com/yJader/FZU-SINTEF-Beamer-Template) |
| 南昌大学 | `ncu` | ✅ [官网直链 (`video.ncu.edu.cn`)](https://video.ncu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=2052782712&wbfileid=AA56FA2DDE6E8D076EF87102A6BCE461) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 中国石油大学（华东） | `upc` | ✅ [官网直链 (`pe.upc.edu.cn`)](https://pe.upc.edu.cn/_upload/article/files/b0/93/04236fd844cda87878f401cbe915/84056b45-24f2-49e6-b9c8-df79fbdebadd.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 郑州大学 | `zzu` | ✅ [`cranbs/ZZU_PPT_Template`](https://github.com/cranbs/ZZU_PPT_Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`zouchenzhen/zzu-beamer-template`](https://github.com/zouchenzhen/zzu-beamer-template) |
| 武汉理工大学 | `whut` | ✅ [`TZUKWAN/wut-ppt`](https://github.com/TZUKWAN/wut-ppt) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`LiUzHiAn/BeamerTemplateWHUT`](https://github.com/LiUzHiAn/BeamerTemplateWHUT) |
| 中国地质大学（武汉） | `cug` | ✅ [`lusunn111/CUG-Template`](https://github.com/lusunn111/CUG-Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Mitsui515/CUG-Beamer-Theme`](https://github.com/Mitsui515/CUG-Beamer-Theme) |
| 华中农业大学 | `hzau` | ✅ [`Makarovcold/HZAU-Graduation-Templates`](https://github.com/Makarovcold/HZAU-Graduation-Templates) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 华中师范大学 | `ccnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`cnkjw/CCNU_BeamerTemplate`](https://github.com/cnkjw/CCNU_BeamerTemplate) |
| 中南财经政法大学 | `zuel` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`leon-ly814/ZUEL-Beamer`](https://github.com/leon-ly814/ZUEL-Beamer) |
| 湖南师范大学 | `hunnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`ljmdzyx1985/HUNNU_Beamer`](https://github.com/ljmdzyx1985/HUNNU_Beamer) |
| 暨南大学 | `jnu` | ✅ [`LiGonghao3/jnu-academic-skills`](https://github.com/LiGonghao3/jnu-academic-skills) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 华南师范大学 | `scnu` | ✅ [官网直链 (`statics.scnu.edu.cn`)](https://statics.scnu.edu.cn/pics/computer/2026/0929/1790670709313660.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Elitedj/SCNU_BeamerTemplate`](https://github.com/Elitedj/SCNU_BeamerTemplate) |
| 广西大学 | `gxu` | ✅ [官网直链 (`acip.gxu.edu.cn`)](https://acip.gxu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1870370705&wbfileid=11407343) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 海南大学 | `hainanu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 西南大学 | `swu` | ✅ [官网直链 (`www.swu.edu.cn`)](https://www.swu.edu.cn/bs/1.jijianlansezhengwuban.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`huangjunjie-cs/college-swu-beamer`](https://github.com/huangjunjie-cs/college-swu-beamer) |
| 四川农业大学 | `sicau` | ✅ [`OpensourceHU/SICAU_theme_PPT`](https://github.com/OpensourceHU/SICAU_theme_PPT) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`xiao-yuling/SICAU-Beamer`](https://github.com/xiao-yuling/SICAU-Beamer) |
| 西南交通大学 | `swjtu` | ✅ [`kakasearch/SWJTU_Graduation`](https://github.com/kakasearch/SWJTU_Graduation) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Solar-WU/SWJTU_Slides_Template`](https://github.com/Solar-WU/SWJTU_Slides_Template) |
| 西南财经大学 | `swufe` | ✅ [官网直链 (`xcb.swufe.edu.cn`)](https://xcb.swufe.edu.cn/__local/1/F5/D3/609A70E994AA38E050A78C2DFF1_639B8F13_2FF0F4D4.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 贵州大学 | `gzu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 云南大学 | `ynu` | ✅ [`zhangmw123/academic-ppt-skill`](https://github.com/zhangmw123/academic-ppt-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 西藏大学 | `utibet` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 西北大学 | `nwu` | ✅ [官网直链 (`fxy.nwu.edu.cn`)](https://fxy.nwu.edu.cn/__local/8/82/FB/DAAC9E6B7ADE08BB58C47AF674F_EE36D59F_6ED410.pptx?e=.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`starryious/NWU-latex-template`](https://github.com/starryious/NWU-latex-template) |
| 西安电子科技大学 | `xidian` | ✅ [`dota-109/Xidian-University-thesis-defense-PPT-template`](https://github.com/dota-109/Xidian-University-thesis-defense-PPT-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ayhe123/XDUbeamer-unofficial`](https://github.com/ayhe123/XDUbeamer-unofficial) |
| 长安大学 | `chd` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 陕西师范大学 | `snnu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 空军军医大学 | `fmmu` | ✅ [官网直链 (`www.fmmu.edu.cn`)](https://www.fmmu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1032281859&wbfileid=13060602) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 青海大学 | `qhu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 宁夏大学 | `nxu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 新疆大学 | `xju` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 石河子大学 | `shzu` | ✅ [官网直链 (`art.shzu.edu.cn`)](https://art.shzu.edu.cn/_upload/article/files/20/ca/5136d01f4b84b5ca03173eb33a0f/9eeec5e7-4074-46d7-b006-bf1b57fd1d4d.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |

## 附：内置职场商务模板（7 套）

| 风格 ID | 名称 | 来源 |
| --- | --- | --- |
| `skyline_blue` | 城市蓝天际线 · 通用工作汇报 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/blue-business-district-corporate-skyline-template/) |
| `glass_tower` | 现代玻璃幕墙 · 大厂与科技企业汇报 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/corporate-glass-skyline-presentation-template/) |
| `executive_gold` | 黑金天际线 · 高管述职与战略汇报 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/executive-skyline-presentation-template/) |
| `corporate_wave` | 深蓝商务流线 · 企业方案与部门汇报 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/blue-wave-corporate-powerpoint-template/) |
| `teal_modern` | 青灰几何商务 · 咨询复盘与内训分享 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/teal-geometry-presentation-template/) |
| `finance_navy` | 金融蓝金 · 经营分析与商业计划 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/global-finance-powerpoint-google-slides-template/) |
| `red_gray_biz` | 经典红灰商务 · 正式年度与国企汇报 (PresentationGO) | [链接](https://www.presentationgo.com/presentation/modern-business-template-powerpoint-google-slides/) |
