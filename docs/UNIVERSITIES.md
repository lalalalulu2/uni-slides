# 高校与科研院所真实模板支持矩阵（共 252 所：全部 147 所双一流 / 港澳 / 海外顶尖名校 / 中科院院所 / 国内特色强校）

> 本表由 [`scripts/generate_universities_doc.py`](../scripts/generate_universities_doc.py) 根据 [`catalog.json`](../skills/uni-slides/templates/catalog.json) 自动生成，请勿手改；CI 会用 `--check` 校验同步。

## 覆盖率总览

| 格式 | 覆盖校数 | 说明 |
| --- | --- | --- |
| **PPTX / POTX** | **162 / 252（64.3%）** | 985 达 **38/39（97.4%）**，全部双一流 104/147，港澳名校 6/8，海外名校 20/39 |
| **HTML (Marp)** | **164 / 252（65.1%）** | 其中 **18** 所为原生 Marp 主题，其余由真实 PPTX 的校徽/底图/校色派生 |
| **LaTeX (Beamer)** | **163 / 252（64.7%）** | 完整 Beamer 主题 157 所 + 仅配色/校徽包 6 所；985 为 39/39，双一流 79/147，港澳 7/8，海外名校 38/39，科研院所 4/4 |

图例：✅ 直接复用真实模板 · 🟡 派生/仅配色（版式由 uni-slides 生成，`build_report.json` 中 `fidelity` 会如实标注）· ⚪ 需用户提供

💡 标注 `需首次发模板 (--save-school)` 的高校/机构为校内网/SSO/WAF 门禁分发；只需把本校/本院所 `.pptx` 发给 Agent 一次即可永久缓存至 `~/.cache/uni-slides/`（同时解锁 PPTX 与派生 HTML），也欢迎通过 [模板提交 Issue](https://github.com/lalalalulu2/uni-slides/issues/new?template=submit-university-template.yml) 共建！

## 一、985 工程高校（39 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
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
| 国防科技大学 | `nudt` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`latexstudio/nudtKeynote`](https://github.com/latexstudio/nudtKeynote) |
| 中山大学 | `sysu` | ✅ [`sysuexam/SYSU-PPT`](https://github.com/sysuexam/SYSU-PPT) | ✅ 原生 Marp ([`cherryamme/Marp-theme_SYSU`](https://github.com/cherryamme/Marp-theme_SYSU)) | ✅ [`LulietLyan/SYSU-Beamer`](https://github.com/LulietLyan/SYSU-Beamer) |
| 华南理工大学 | `scut` | ✅ [`MikeHuang2000/SCUT-PPT-Template-HMK`](https://github.com/MikeHuang2000/SCUT-PPT-Template-HMK) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`wanglh03/SCUT-Beamer-Theme`](https://github.com/wanglh03/SCUT-Beamer-Theme) |
| 四川大学 | `scu` | ✅ [`NING0121/SCU_PPT_template`](https://github.com/NING0121/SCU_PPT_template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`FvNCCR228/SCU-Beamer-Theme`](https://github.com/FvNCCR228/SCU-Beamer-Theme) |
| 电子科技大学 | `uestc` | ✅ [`pyzw618/uestc-create`](https://github.com/pyzw618/uestc-create) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`wangzhengren/UESTC_Beamer`](https://github.com/wangzhengren/UESTC_Beamer) |
| 重庆大学 | `cqu` | ✅ [公开直链 (`github.com`)](https://github.com/Zhaoyihang-PRC/cqu-ppt-skill/releases/download/v1.1.0/CQU-PPT-Skill-LayoutOnly-Windows-v1.1.0.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Will-hxw/CQU-Beamer-LaTeXPPT`](https://github.com/Will-hxw/CQU-Beamer-LaTeXPPT) |
| 西安交通大学 | `xjtu` | ✅ [`hongzhuan/XJTU-PPT-template`](https://github.com/hongzhuan/XJTU-PPT-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`yeliqin666/xjtu-slide-latex-template`](https://github.com/yeliqin666/xjtu-slide-latex-template) |
| 西北工业大学 | `nwpu` | ✅ [`Drunk-guardian/Nwpu-Ppt`](https://github.com/Drunk-guardian/Nwpu-Ppt) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ruiguoz/NWPU-BEAMER`](https://github.com/ruiguoz/NWPU-BEAMER) |
| 西北农林科技大学 | `nwafu` | ✅ [官网直链 (`xj.nwafu.edu.cn`)](https://xj.nwafu.edu.cn/docs/2025-12/9b5b2fdc1a4940abb265a50f6a350bbc.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | 🟡 仅配色+校徽 ([University_Beamer_Collection `NWAFU`](https://github.com/Anthony827624/University_Beamer_Collection)) |
| 兰州大学 | `lzu` | ✅ [官网直链 (`ms.lzu.edu.cn`)](https://ms.lzu.edu.cn/upload/history/uploadfiles/xyzy/2023/7/202307281528233091.rar)；另含可选：`--variant red_classic` (兰大至公堂经典红（官方）) / `--variant blue_lineart` (兰大科技蓝线稿（官方）) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Monika-shipship/Elegant-LZU-beamer`](https://github.com/Monika-shipship/Elegant-LZU-beamer) |

## 二、中国科学院大学（1 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 中国科学院大学 | `ucas` | ✅ [`Kyushh0521/UCAS_PPT`](https://github.com/Kyushh0521/UCAS_PPT) | ✅ 原生 Marp ([`szw0407/Marp-Theme-for-UCAS`](https://github.com/szw0407/Marp-Theme-for-UCAS)) | ✅ [`zondie17/UCAS_Beamer`](https://github.com/zondie17/UCAS_Beamer) |

## 三、中科院核心院所与科研实验室（4 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 中国科学院计算技术研究所 | `cas-ict` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`cococo2000/ICT-Beamer`](https://github.com/cococo2000/ICT-Beamer) |
| 中国科学院自动化研究所 | `cas-ia` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`mashijie1028/UCAS-CASIA-Beamer-Theme`](https://github.com/mashijie1028/UCAS-CASIA-Beamer-Theme) |
| 中国科学院软件研究所 | `cas-iscas` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`lkcp/TCA-Beamer`](https://github.com/lkcp/TCA-Beamer) |
| 鹏城实验室 | `pcl` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`AnikiFan/campus-beamer`](https://github.com/AnikiFan/campus-beamer) |

## 四、港澳顶尖名校（8 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 香港大学 | `hku` | ✅ [`ZiliangMiao/HKU_PPT_Template`](https://github.com/ZiliangMiao/HKU_PPT_Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`rqhu1995/hku-beamer-theme`](https://github.com/rqhu1995/hku-beamer-theme) |
| 香港中文大学 | `cuhk` | ✅ [`Nekoion/CUHK_PPT_Template`](https://github.com/Nekoion/CUHK_PPT_Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`yuehaowang/CUHK-Beamer-Template`](https://github.com/yuehaowang/CUHK-Beamer-Template) |
| 香港科技大学 | `hkust` | 需首次发模板 (`--save-school`) | ✅ 原生 Marp ([`Tonanguyxiro/HKUST-GZ_Marpit_Template`](https://github.com/Tonanguyxiro/HKUST-GZ_Marpit_Template)) | ✅ [`Liu-KM/hkust-beamer-template`](https://github.com/Liu-KM/hkust-beamer-template) |
| 香港理工大学 | `polyu` | ✅ [`quietkernellatent-node/polyu-presentation-powerpoint-template`](https://github.com/quietkernellatent-node/polyu-presentation-powerpoint-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`wurahara/PolyU-Beamer-Slides`](https://github.com/wurahara/PolyU-Beamer-Slides) |
| 香港城市大学 | `cityu` | ✅ [`caomingqi404-bit/cityu-presentation-style`](https://github.com/caomingqi404-bit/cityu-presentation-style) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`inscripoem/cityu-beamer`](https://github.com/inscripoem/cityu-beamer) |
| 香港浸会大学 | `hkbu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Extious/HKBU-presentation-Beamer`](https://github.com/Extious/HKBU-presentation-Beamer) |
| 澳门大学 | `um` | ✅ [`ArMiku/latex-UM-template`](https://github.com/ArMiku/latex-UM-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`dainachiba/MacauMetropolis`](https://github.com/dainachiba/MacauMetropolis) |
| 澳门科技大学 | `must` | ✅ [官网直链 (`www.must.edu.mo`)](https://www.must.edu.mo/images/FHTM/files/FHTM_PPT_Template_2023.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |

## 五、海外顶尖名校（北美 / 英国 / 新加坡 / 欧陆 / 亚太）（39 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 麻省理工学院 | `mit` | ✅ [官网直链 (`www.csail.mit.edu`)](https://www.csail.mit.edu/sites/default/files/CSAIL-logo-Server_Assets/PPTX-Key/CSAIL_PPTX-Horizontal_footer.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`jtriley/mit-beamer`](https://github.com/jtriley/mit-beamer) |
| 斯坦福大学 | `stanford` | ✅ [`acarva203/stanford-uit-slides`](https://github.com/acarva203/stanford-uit-slides)；另含可选：`--variant stanford_med` (Stanford Medicine 16:9 (stanford.edu 官方)) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`sanhacheong/stanford-beamer-presentation`](https://github.com/sanhacheong/stanford-beamer-presentation) |
| 卡内基梅隆大学 | `cmu` | ✅ [`Ankur-Deka/CMU-RI-Presentation-Template`](https://github.com/Ankur-Deka/CMU-RI-Presentation-Template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`rjturner/cmu-beamer`](https://github.com/rjturner/cmu-beamer) |
| 加州大学伯克利分校 | `berkeley` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`zacharylhertz/berkeley-beamer-theme`](https://github.com/zacharylhertz/berkeley-beamer-theme) |
| 哈佛大学 | `harvard` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`IQSS/iqss-beamer-theme`](https://github.com/IQSS/iqss-beamer-theme) |
| 哥伦比亚大学 | `columbia` | ✅ [`singularitti/beamerthemecu`](https://github.com/singularitti/beamerthemecu) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`singularitti/beamerthemecu`](https://github.com/singularitti/beamerthemecu) |
| 纽约大学 | `nyu` | ✅ [公开直链 (`drive.google.com`)](https://drive.google.com/uc?export=download&id=1FJw9pxcpq-DVSn0L2Jhe8UhDYWWzFRAv) | ✅ 原生 Marp ([`andrew/nyu-lecture`](https://github.com/andrew/nyu-lecture)) | ✅ [`unqueued/NYU-beamer-template`](https://github.com/unqueued/NYU-beamer-template) |
| 康奈尔大学 | `cornell` | ✅ [官网直链 (`www.classe.cornell.edu`)](https://www.classe.cornell.edu/rsrc/Home/Internal/Communications/Templates/CLASSE_Template_16_9.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`kaimast/cornell-beamer`](https://github.com/kaimast/cornell-beamer) |
| 伊利诺伊大学厄巴纳-香槟分校 | `uiuc` | ✅ [官网直链 (`vetmed.illinois.edu`)](https://vetmed.illinois.edu/designgroup/wp-content/uploads/sites/60/2021/06/PowerPoint-Blue-wide.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`mayhewsw/uiuc-beamer-theme`](https://github.com/mayhewsw/uiuc-beamer-theme) |
| 密歇根大学 | `umich` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`fmrifrey/umich-beamer-theme`](https://github.com/fmrifrey/umich-beamer-theme) |
| 佐治亚理工学院 | `gatech` | ✅ [官网直链 (`brand.gatech.edu`)](https://brand.gatech.edu/system/files/assets/zip/2026-12/GeorgiaTech-PPTs-2026.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`astomodynamics/GT-presentation-template`](https://github.com/astomodynamics/GT-presentation-template) |
| 加州大学洛杉矶分校 | `ucla` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`greene-giant/beamer-UCLA`](https://github.com/greene-giant/beamer-UCLA) |
| 宾夕法尼亚大学 | `upenn` | ✅ [官网直链 (`www.engineering.upenn.edu`)](https://www.engineering.upenn.edu/~cis7000a/Spring19/assets/ppt/paper_presentation_template.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`jidingz/Wharton-Beamer-Template`](https://github.com/jidingz/Wharton-Beamer-Template) |
| 普林斯顿大学 | `princeton` | ✅ [官网直链 (`environment.princeton.edu`)](https://environment.princeton.edu/wp-content/uploads/2022/07/HMEI-Template.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`cisgroup/princeton-beamer`](https://github.com/cisgroup/princeton-beamer) |
| 耶鲁大学 | `yale` | ✅ [官网直链 (`library.identity.yale.edu`)](http://library.identity.yale.edu/pdf/powerpoint/YUL_PPT_Template_White-with-Georgia.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`yidinghao/yale-beamer`](https://github.com/yidinghao/yale-beamer) |
| 加州理工学院 | `caltech` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`jsh9/Caltech-beamer-theme`](https://github.com/jsh9/Caltech-beamer-theme) |
| 得克萨斯大学奥斯汀分校 | `utexas` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`itsahmedkhalil/UT-Austin-Beamer-Template`](https://github.com/itsahmedkhalil/UT-Austin-Beamer-Template) |
| 多伦多大学 | `utoronto` | ✅ [官网直链 (`deptmedicine.utoronto.ca`)](https://deptmedicine.utoronto.ca/sites/default/files/2020_dom_ppt_template.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`schuberm/beamer-uoft`](https://github.com/schuberm/beamer-uoft) |
| 英属哥伦比亚大学 | `ubc` | ✅ [官网直链 (`facdev.med.ubc.ca`)](https://facdev.med.ubc.ca/wp-content/uploads/2022/09/BLANK_UBC_UGME_Lecture_Template1.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`juntaic7/UBC-Beamer-Template-Modern`](https://github.com/juntaic7/UBC-Beamer-Template-Modern) |
| 滑铁卢大学 | `uwaterloo` | ✅ [官网直链 (`uwaterloo.ca`)](https://uwaterloo.ca/health/sites/default/files/uploads/documents/health_digital_screen_template.potx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`tbekolay/waterloo`](https://github.com/tbekolay/waterloo) |
| 新加坡国立大学 | `nus` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`gzagatti/nus-theme-beamer`](https://github.com/gzagatti/nus-theme-beamer) |
| 南洋理工大学 | `ntu-sg` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`KNN-07/NTU-Beamer-Templete`](https://github.com/KNN-07/NTU-Beamer-Templete) |
| 牛津大学 | `oxford` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`ssloxford/beamer-oxford`](https://github.com/ssloxford/beamer-oxford) |
| 剑桥大学 | `cambridge` | ✅ [官网直链 (`pdac.ch.cam.ac.uk`)](https://pdac.ch.cam.ac.uk/files/Templates/AthenaSWANGreenImpactSilverV1.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`RSE-Cambridge/HPCS-UoC-Beamer`](https://github.com/RSE-Cambridge/HPCS-UoC-Beamer) |
| 帝国理工学院 | `imperial` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`ImperialCollegeLondon/imperial_latex_templates`](https://github.com/ImperialCollegeLondon/imperial_latex_templates) |
| 伦敦大学学院 | `ucl` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`UCL/ucl-beamer`](https://github.com/UCL/ucl-beamer) |
| 爱丁堡大学 | `edinburgh` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`mthulin/UoE-beamer`](https://github.com/mthulin/UoE-beamer) |
| 曼彻斯特大学 | `manchester` | ✅ [官网直链 (`documents.manchester.ac.uk`)](https://documents.manchester.ac.uk/display.aspx?DocID=61849) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`mundya/unofficial-university-of-manchester-beamer`](https://github.com/mundya/unofficial-university-of-manchester-beamer) |
| 伦敦国王学院 | `kcl` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`eladden/KCL-Presentation-Template`](https://github.com/eladden/KCL-Presentation-Template) |
| 华威大学 | `warwick` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Yiming-M/Warwick-Beamer-Template`](https://github.com/Yiming-M/Warwick-Beamer-Template) |
| 苏黎世联邦理工学院 | `eth` | ✅ [`ethz-asl/asl-student-templates`](https://github.com/ethz-asl/asl-student-templates) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ethz-asl/asl-student-templates`](https://github.com/ethz-asl/asl-student-templates) |
| 洛桑联邦理工学院 | `epfl` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`jupall/EPFLtemplate`](https://github.com/jupall/EPFLtemplate) |
| 慕尼黑工业大学 | `tum` | ✅ [官网直链 (`www.asg.ed.tum.de`)](https://www.asg.ed.tum.de/fileadmin/w00cip/bgd/_my_direct_uploads/BGD_SlideMaster_New.potx) | ✅ 原生 Marp ([`hofbi/tum-marp-template`](https://github.com/hofbi/tum-marp-template)) | ✅ [`joulz/beamer-tum`](https://github.com/joulz/beamer-tum) |
| 新南威尔士大学 | `unsw` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`lsy3/beamer-unsw-theme`](https://github.com/lsy3/beamer-unsw-theme) |
| 墨尔本大学 | `unimelb` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`zjjdes/UoM_beamer`](https://github.com/zjjdes/UoM_beamer) |
| 悉尼大学 | `usyd` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`malramsay64/usyd-beamer-theme`](https://github.com/malramsay64/usyd-beamer-theme) |
| 东京大学 | `utokyo` | 需首次发模板 (`--save-school`) | ✅ 原生 Marp ([`nonotoy/marp_ut_hayashilab`](https://github.com/nonotoy/marp_ut_hayashilab)) | ⚪ 需提供 `.sty` |
| 韩国科学技术院 | `kaist` | ✅ [官网直链 (`me.kaist.ac.kr`)](https://me.kaist.ac.kr/data/data_010100.html?down=2415412181_ucpNCx8L_20250401071900.Zip&file_name=ME+PPT+Template.Zip&size=9999577&board_name=upload/board5) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`mewspring/kaist-beamer-template`](https://github.com/mewspring/kaist-beamer-template) |
| 国立台湾大学 | `ntu-tw` | ✅ [官网直链 (`ga.ntu.edu.tw`)](https://ga.ntu.edu.tw/main_ch/fileRename/fileRename/136/2203/1/8/PPt.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`liangchenn/ntu-beamer-template`](https://github.com/liangchenn/ntu-beamer-template) |

## 六、双一流（非 211）全部高校（31 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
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
| 中央美术学院 | `cafa` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 中央戏剧学院 | `chntheatre` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 中国音乐学院 | `ccmusic` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 北京协和医学院 | `pumc` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 中国人民公安大学 | `ppsuc` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 天津中医药大学 | `tjutcm` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 上海海洋大学 | `shou` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 上海中医药大学 | `shutcm` | ✅ [官网直链 (`www.shutcm.edu.cn`)](https://www.shutcm.edu.cn/_upload/article/files/9b/72/0e19047d4534953fce3dbedf015b/f0001353-f78b-4b38-86f9-e4c7532646d8.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 上海体育大学 | `sus` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 上海音乐学院 | `shcmusic` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 南京中医药大学 | `njucm` | ✅ [官网直链 (`www.njucm.edu.cn`)](https://www.njucm.edu.cn/_upload/article/files/92/20/4c6f3d0e4344a90c6b457cf20a44/72b69fe3-c316-4c52-903a-4a5c042f1309.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 中国美术学院 | `caa` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 广州中医药大学 | `gzucm` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 广州医科大学 | `gzhmu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 成都中医药大学 | `cdutcm` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |

## 七、新型研究型 / 中外合办 / 医药财经政法及特色强校（54 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
| --- | --- | --- | --- | --- |
| 西湖大学 | `westlake` | ✅ [`52liyitong/Westlake-beamer`](https://github.com/52liyitong/Westlake-beamer) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`zhoubay/WestlakeU-Beamer-Theme`](https://github.com/zhoubay/WestlakeU-Beamer-Theme) |
| 香港中文大学（深圳） | `cuhksz` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`shawkui/CUHK-Shenzhen-Beamer-Template`](https://github.com/shawkui/CUHK-Shenzhen-Beamer-Template) |
| 香港科技大学（广州） | `hkustgz` | ✅ [`HAI-HKUST/HKUST-GZ-Templates-PPT`](https://github.com/HAI-HKUST/HKUST-GZ-Templates-PPT)；另含可选：`--variant navy_campus` (港科广深蓝校园实景版) | ✅ 原生 Marp ([`Tonanguyxiro/HKUST-GZ_Marpit_Template`](https://github.com/Tonanguyxiro/HKUST-GZ_Marpit_Template)) | ✅ [`ruiguoz/HKUSTGZ-BEAMER`](https://github.com/ruiguoz/HKUSTGZ-BEAMER) |
| 深圳大学 | `szu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Donji-zzZ/SZU-beamer-template`](https://github.com/Donji-zzZ/SZU-beamer-template) |
| 西交利物浦大学 | `xjtlu` | ✅ [`sunfanglu/xjtlu-ppt-template-skill`](https://github.com/sunfanglu/xjtlu-ppt-template-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 杭州电子科技大学 | `hdu` | ✅ [`tianshuo886/hdu-ppt-master-templates`](https://github.com/tianshuo886/hdu-ppt-master-templates) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`leozhao2333/HDU-beamer`](https://github.com/leozhao2333/HDU-beamer) |
| 重庆邮电大学 | `cqupt` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`AFelixLiu/cqupt-beamer-template`](https://github.com/AFelixLiu/cqupt-beamer-template) |
| 浙江工业大学 | `zjut` | ✅ [`jasonlius/ZJUT-pptTemplate`](https://github.com/jasonlius/ZJUT-pptTemplate) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 广东工业大学 | `gdut` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`jiahaoli57/GDUT-Beamer-Template`](https://github.com/jiahaoli57/GDUT-Beamer-Template) |
| 江苏大学 | `ujs` | ✅ [官网直链 (`rcb.ujs.edu.cn`)](https://rcb.ujs.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1974918301&wbfileid=C751AE42D645F8A77D1E521D40C6F76C) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`XCMB-haochi/JSU-Beamer-template`](https://github.com/XCMB-haochi/JSU-Beamer-template) |
| 燕山大学 | `ysu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`bahayonghang/academic-writing-skills`](https://github.com/bahayonghang/academic-writing-skills) |
| 北京语言大学 | `blcu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 南方医科大学 | `smu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Water-bros/SMU_BeamerTemplate`](https://github.com/Water-bros/SMU_BeamerTemplate) |
| 哈尔滨医科大学 | `hrbmu` | ✅ [官网直链 (`hydly.hrbmu.edu.cn`)](https://hydly.hrbmu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1754064048&wbfileid=12680371) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 温州医科大学 | `wmu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 东北财经大学 | `dufe` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Eriksas/DufeBeamer`](https://github.com/Eriksas/DufeBeamer) |
| 江西财经大学 | `jxufe` | ✅ [官网直链 (`news.jxufe.edu.cn`)](https://news.jxufe.edu.cn/uploadfile/82/Attachment/823a925669.rar) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 浙江工商大学 | `zjgsu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`MIracleyin/ZJGSU-Beamer-Theme`](https://github.com/MIracleyin/ZJGSU-Beamer-Theme) |
| 西南政法大学 | `swupl` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 宁波诺丁汉大学 | `unnc` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`shenhaoyuan0218/unnc-beamer-template`](https://github.com/shenhaoyuan0218/unnc-beamer-template) |
| 上海纽约大学 | `nyush` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`unqueued/NYU-beamer-template`](https://github.com/unqueued/NYU-beamer-template) |
| 昆山杜克大学 | `dku` | ✅ [官网直链 (`signature-work.dukekunshan.edu.cn`)](https://signature-work.dukekunshan.edu.cn/wp-content/uploads/2025/03/DKU-PPT-Template-16-9-ratio.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`EricZQu/DKU-beamer-presentation`](https://github.com/EricZQu/DKU-beamer-presentation) |
| 青岛大学 | `qdu` | ✅ [官网直链 (`ibc.qdu.edu.cn`)](http://ibc.qdu.edu.cn/__local/B/9B/CD/75D2C64846687216751A96E6917_F2A59AD6_3B588.zip?e=.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 杭州师范大学 | `hznu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Tianbaidi/Hznu_Beamer_Template`](https://github.com/Tianbaidi/Hznu_Beamer_Template) |
| 山东师范大学 | `sdnu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 武汉科技大学 | `wust` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Bowen1911/wust_beamer`](https://github.com/Bowen1911/wust_beamer) |
| 湖北大学 | `hubu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`jinxiaoxiya/HuBu_Beamer_Theme`](https://github.com/jinxiaoxiya/HuBu_Beamer_Theme) |
| 长沙理工大学 | `csust` | ✅ [`mytechdream/CSUST-Thesis-PPT-template`](https://github.com/mytechdream/CSUST-Thesis-PPT-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 上海师范大学 | `shnu` | ✅ [官网直链 (`segs.shnu.edu.cn`)](https://segs.shnu.edu.cn/_upload/article/files/75/bf/0d88198b45129dfd23cc51d9b407/63a4d690-f0dc-4755-98bd-9c690877023e.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 桂林电子科技大学 | `guet` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`wrm244/GUETBeamer`](https://github.com/wrm244/GUETBeamer) |
| 上海理工大学 | `usst` | ✅ [`hunqianmeng/USST-Defense-Templates`](https://github.com/hunqianmeng/USST-Defense-Templates)；另含可选：`--variant library_blue` (上理新馆青阶学术版) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`usstxw/usst-beamer-template`](https://github.com/usstxw/usst-beamer-template) |
| 上海海事大学 | `shmtu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`a645162/SHMTU-Beamer-Theme`](https://github.com/a645162/SHMTU-Beamer-Theme) |
| 上海电力大学 | `shiep` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`SUEPaper/LaTeX-Talk`](https://github.com/SUEPaper/LaTeX-Talk) |
| 江苏科技大学 | `just` | ✅ [官网直链 (`justmeti.just.edu.cn`)](https://justmeti.just.edu.cn/_upload/article/files/ce/0b/a5f68dd4401a88866a61cacedb64/6e11de05-2ce2-4405-8a55-1e6781393cc1.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 浙江理工大学 | `zstu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`spartajet/zstu-beamer`](https://github.com/spartajet/zstu-beamer) |
| 中国计量大学 | `cjlu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Andre-0411/hiTouyingBeamer`](https://github.com/Andre-0411/hiTouyingBeamer) |
| 东莞理工学院 | `dgut` | ✅ [官网直链 (`zfx.dgut.edu.cn`)](https://zfx.dgut.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1545777995&wbfileid=92119C5D133FC45E3B4CEDCFF2E13977) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 西安建筑科技大学 | `xauat` | ✅ [官网直链 (`som.xauat.edu.cn`)](https://som.xauat.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1549167910&wbfileid=1C6E906A8DBB8540EFDF2AAF886449DE) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 哈尔滨理工大学 | `hrbust` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`ryx1447368303-spec/HRBUST-ACM-ICPC-Beamer-Theme`](https://github.com/ryx1447368303-spec/HRBUST-ACM-ICPC-Beamer-Theme) |
| 河南理工大学 | `hpu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`potatogood/HPU_Beamer_Template`](https://github.com/potatogood/HPU_Beamer_Template) |
| 兰州交通大学 | `lzjtu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`xiaozhou-67/LZU-Beamer-Slide`](https://github.com/xiaozhou-67/LZU-Beamer-Slide) |
| 江西师范大学 | `jxnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`JXNUACS/JXNU-Beamer-Template`](https://github.com/JXNUACS/JXNU-Beamer-Template) |
| 河南师范大学 | `htu` | ✅ [官网直链 (`www.htu.edu.cn`)](https://www.htu.edu.cn/_upload/article/files/ee/39/b26d0f8e497a94cc347c7c992a73/1f3614ca-a3d9-4862-813b-04468ea6da2c.zip)；另含可选：`--variant official_red` (河南师大官方红版（厚德博学）) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 天津师范大学 | `tjnu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`zhangb-dev/college-beamer`](https://github.com/zhangb-dev/college-beamer) |
| 四川师范大学 | `sicnu` | ✅ [`hornhuang/ppt_themes`](https://github.com/hornhuang/ppt_themes) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`maryfengwr/sicnu-beamer`](https://github.com/maryfengwr/sicnu-beamer) |
| 重庆医科大学 | `cqmu` | ✅ [官网直链 (`vi.cqmu.edu.cn`)](https://vi.cqmu.edu.cn/system/_content/download.jsp?urltype=news.DownloadAttachUrl&owner=1722718695&wbfileid=24425831A271B07C121F3015D79F46E6) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 南京财经大学 | `nufe` | ✅ [官网直链 (`www.nufe.edu.cn`)](https://www.nufe.edu.cn/img/ppt.zip) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`betelgit/NUFE-Beamer-Theme`](https://github.com/betelgit/NUFE-Beamer-Theme) |
| 南京审计大学 | `nau` | ✅ [官网直链 (`sxy.nau.edu.cn`)](https://sxy.nau.edu.cn/_upload/article/files/4f/32/7526f1d44bb6a4e18e5376d5faed/2d421020-e96a-4d76-8105-e85e5321db8a.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 浙江财经大学 | `zufe` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`Y1fanHE/zufe-beamer-template`](https://github.com/Y1fanHE/zufe-beamer-template) |
| 广东外语外贸大学 | `gdufs` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`KELP0122/GDUFS_beamer_typeA`](https://github.com/KELP0122/GDUFS_beamer_typeA) |
| 北京建筑大学 | `bucea` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`VIP233333/BUCEA-beamer`](https://github.com/VIP233333/BUCEA-beamer) |
| 北京信息科技大学 | `bistu` | ✅ [官网直链 (`vi.bistu.edu.cn`)](https://vi.bistu.edu.cn/docs/2024-05/956e7c7cac3d49a4868acb9a5417258f.pptx)；另含可选：`--variant work_summary` (北信息官方VI·工作总结通用版) / `--variant international` (北信息官方VI·国际交流通用版) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 湖南农业大学 | `hunau` | ✅ [官网直链 (`www.hunau.edu.cn`)](https://www.hunau.edu.cn/zjnd/whbs/sjxxsbxt/dmtbgxt/202005/P020200512412710617407.zip)；另含可选：`--variant official_red` (湘农官方VI·常规红版) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 西南科技大学 | `swust` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`wysng/swust_beamer`](https://github.com/wysng/swust_beamer) |

## 八、211 工程高校（非 985）（76 所）

| 高校 / 机构 | 代码 | PPTX 模板来源 | HTML (Marp) | LaTeX (Beamer) |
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
| 南京理工大学 | `njust` | ✅ [`twilight-mu/baoyan_experience`](https://github.com/twilight-mu/baoyan_experience) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`Andrew5c/NJUST-beamer-LaTeX`](https://github.com/Andrew5c/NJUST-beamer-LaTeX) |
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
| 贵州大学 | `gzu` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`francisol/GZUthesis-template`](https://github.com/francisol/GZUthesis-template) |
| 云南大学 | `ynu` | ✅ [`zhangmw123/academic-ppt-skill`](https://github.com/zhangmw123/academic-ppt-skill) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ⚪ 需提供 `.sty` |
| 西藏大学 | `utibet` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ⚪ 需提供 `.sty` |
| 西北大学 | `nwu` | ✅ [官网直链 (`fxy.nwu.edu.cn`)](https://fxy.nwu.edu.cn/__local/8/82/FB/DAAC9E6B7ADE08BB58C47AF674F_EE36D59F_6ED410.pptx?e=.pptx) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`starryious/NWU-latex-template`](https://github.com/starryious/NWU-latex-template) |
| 西安电子科技大学 | `xidian` | ✅ [`dota-109/Xidian-University-thesis-defense-PPT-template`](https://github.com/dota-109/Xidian-University-thesis-defense-PPT-template) | 🟡 由真实 PPTX 派生（校徽/底图/校色 + 通用版式） | ✅ [`ayhe123/XDUbeamer-unofficial`](https://github.com/ayhe123/XDUbeamer-unofficial) |
| 长安大学 | `chd` | 需首次发模板 (`--save-school`) | ⚪ 需提供模板 | ✅ [`sow1nk/beamer_chd_main`](https://github.com/sow1nk/beamer_chd_main) |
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
