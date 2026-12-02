# OOXML 原生 Morph 与视频双保险手册

本手册记录了 PowerPoint（Office 365 / 2021+）与 WPS 演示在原生平滑切换（Morph）和内嵌 MP4 播放中的底层坑位与 100% 根治方案。所有逻辑均已封装至 `../scripts/pptx_motion_helpers.py`。

---

## 一、OOXML 元素顺序硬约束（违反会导致文件报错或动效失效）

在 `<p:sld>` 下，子元素必须严格遵循顺序：
1. `<p:cSld>`
2. `<p:clrMapOvr>`
3. `<mc:AlternateContent>`（包含 `<p159:morph/>`）或 `<p:transition>`
4. `<p:timing>`（如有）

**铁律**：插入 `<p:transition>` 或 `<mc:AlternateContent>` 时，若当前页存在 `<p:timing>`，必须插入到 `<p:timing>` **之前**，严禁直接 `.append()` 到末尾！

---

## 二、原生 Morph 平滑切换（无冲突最佳实践）

1. **命名配对规则**：
   - 在连续两页之间，希望产生丝滑缩放、位移动效的元素（文本框、线条、色块、图片），必须赋予**完全相同的 `!!` 前缀名称**（例如 `!!headline`、`!!item_1`、`!!rule_1`、`!!stat_left`）。
   - XML 启用按对象平滑切换：
     ```xml
     <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
       <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
         <p:transition spd="med" advClick="1">
           <p159:morph option="byObject"/>
         </p:transition>
       </mc:Choice>
       <mc:Fallback>
         <p:transition spd="med" advClick="1"><p:fade thruBlk="0"/></p:transition>
       </mc:Fallback>
     </mc:AlternateContent>
     ```
2. **禁止在纯 Morph 页混加 `<p:timing>`**：
   - 若在 Morph 页叠加额外的页面进入动画，WPS 与部分 PowerPoint 版本会将平滑切换降级为普通淡入淡出。
   - **多步递进揭晓的正确做法**：拆分成连续多页 + Morph（例如：逐条累计高亮 3 个观点 = 4 页 Morph；列表 4 项缩小收左 + 右侧 3 底线弹出 = 2 页 Morph；求美者档案柔灰退后 + 底部悬念红字浮现 = 2 页 Morph）。

---

## 三、内嵌 MP4 视频三大顽疾与 100% 根治方案

### 顽疾 1：切入视频页瞬间闪出尾帧（剧透） vs 播完弹回首帧（尾帧消失）
- **根因**：PowerPoint / WPS 切入视频页未起播前的瞬间显示 `poster_frame_image`；播完后某些版本播放器又会把画面复位回 `poster_frame_image`。用尾帧做封面会剧透，用首帧做封面播完又会变白！
- **双保险终极根治方案**（已内置于 `add_mg_slide`）：
  1. **视频底层**：使用 Remotion `--frame=0` 导出的**纯白/初始态零剧透首帧**作为 `poster_frame_image`，并在 `<p:cMediaNode>` 显式加上 `showWhenStopped="1"` + `<p:cTn fill="hold">`。
  2. **高清尾帧顶层锁死**：同页最顶层叠放一张与视频最后一帧逐像素一致的 1080p PNG（`--frame=LAST`），注册进 `<p:bldLst><p:bldP spid="..." grpId="0"/></p:bldLst>`，并在 `mainSeq` 中挂接与视频同组的 `withEffect` 显现动画（`style.visibility = visible`, `fill="hold"`），`delay = 视频总时长(ms) - 350ms`（落在视频最后 0.8–1.2s 的静止尾段内）。
  3. **三重收益**：
     - 切入第 0ms：顶层尾帧图处于 `<p:bldLst>` 隐藏态 → 只露零剧透首帧！
     - 播到尾段静止时：像素级一致的高清尾帧图无感接管并 `fill="hold"` 永久锁死 → 无论停留多久、无论软件是否回弹底层封面，大屏永远死死定格在高清尾帧！
     - 编辑/缩略图视图：左侧缩略图直接展示高清成品画面，不再是一片空白！

### 顽疾 2：循环演示视频每播完一轮就“闪一下”
- **根因**：短周期视频（如 6 秒）在 `repeatCount="indefinite"` 循环时，播放器每次 `seek(0)` 清解码缓冲都会重绘闪烁；若单周期视频包含 Remotion 默认的空音轨，拼接时还易产生 DTS 警告导致卡帧。
- **根治方案**：
  1. 动画代码全部采用 `sin/cos` 数学闭合，保证第 0 帧与末帧逐像素无跳变；
  2. 使用 Remotion 内置 `ffmpeg` 去掉空音轨（`-an`），用 `concat` demuxer 将单周期无损连续重编码为 **60–90 秒**纯视频流（覆盖台上讲解该页的完整时长，零 `seek(0)`），再保留 `repeatCount="indefinite"` 作为超时兜底：
     ```bash
     python3 -c "open('concat_list.txt','w').write('\n'.join([\"file 'unit_6s.mp4'\"]*15)+'\n')"
     npx remotion ffmpeg -y -f concat -safe 0 -i concat_list.txt -an \
       -c:v libx264 -preset fast -crf 23 -pix_fmt yuv420p -movflags +faststart loop_90s.mp4
     ```

### 顽疾 3：视频页要无缝承接上一页静态 PPT 做镜头推进
- **根治方案**：
  1. 视频第 0 帧按精确换算比例 **`1 in = 144.0 px`、`1 pt = 2.0 px`**（针对 `13.333 × 7.5 in` → `1920 × 1080 px`）1:1 复刻上一页所有元素位置、字号与色值；
  2. 该视频页**关闭页面淡入过渡**（`transition_fade=False`，0ms 瞬切）；
  3. 切页瞬间观众完全察觉不到翻页，上一页元素直接“活起来”推进放大进入下一幕。
