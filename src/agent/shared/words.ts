// What words of a request or an answer say, whatever file they are about.
/** Words that say something was done. */
export const DONE =
  /已(?:经|把|将|为|在|按|根据|对|全部|统一)?[^，。]{0,30}(?:改|换|加|增|删|移|做|调|统一|翻译|重|更新|设|拆|合并|修|清理|整理|排序|排好|建|生成|写入|填|标[成上为]|转|插入|应用|冻结|筛选|汇总)|(?:改|加|做|换|调|删|移|修|填|排|建|整理|标)(?:好|完|掉)了|(?:更新|添加|创建|新增|新建|汇总|插入|设置|删除|整理|清理|统一|生成|绘制|替换|合并|排序|筛选|标记|应用|填充|写入|移动|复制|转换)了|正在(?:为|给|把|将|对|在)?[^，。]{0,24}(?:加|建|改|换|设|删|整理|清理|生成|插入|排序|筛选|标)|我把|\bI(?:’ve|'ve| have)?(?: now| just)? (?:added|changed|moved|deleted|removed|rebuilt|made|updated|replaced|renamed|shortened|tightened|translated|applied|set|turned|redesigned|rewrote|rewritten|enlarged|aligned|split|merged|created|built|fixed|cleaned|corrected|sorted|filtered|highlighted|inserted|converted|summari[sz]ed|formatted|filled|frozen|froze|combined|written|wrote|put|colou?red|marked|calculated)\b|\b(?:is|are|has|have|shows?) now\b|\bnow (?:has|have|is|are|shows?|makes?)\b/i;
/** Words that ask the person for something. */
export const ASKS =
  /[?？]\s*$|请(?:先)?(?:提供|告诉|说明|给出|补充|确认)|\bplease (?:provide|tell|share|give|send|let me know|confirm)\b/i;
/** A request that agrees to what was said before it. */
export const YES =
  /^\s*(?:是的?|对|好的?|行|可以|没问题|同意|按你说的|就这样|照做|yes|yep|sure|ok(?:ay)?|please do|go ahead|do (?:it|that)|sounds good)(?![\w])/i;
