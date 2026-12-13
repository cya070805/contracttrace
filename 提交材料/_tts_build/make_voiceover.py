# -*- coding: utf-8 -*-
"""生成 ContractTrace 演示视频旁白（年轻男声 zh-CN-YunxiNeural），按分镜分段合成后拼接。"""
import asyncio, json, os, subprocess, sys
import edge_tts
import imageio_ffmpeg

VOICE = "zh-CN-YunxiNeural"
RATE = sys.argv[1] if len(sys.argv) > 1 else "+8%"
PITCH = sys.argv[2] if len(sys.argv) > 2 else "+2Hz"
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.dirname(HERE), "04_演示视频旁白.mp3")

# (文本, 段后停顿秒)
SEGMENTS = [
    ("这是 ContractTrace，赛题零一。", 0.55),
    ("客户给律师的材料，散在邮件里、微信里、电话纪要里，还有两版不一样的合同里。同一件事，有好几个说法。", 0.5),
    ("我们不替律师做决定。我们只负责，把三件事摆在同一屏上：谁说了什么，哪两条在打架，哪一条能签。", 0.9),

    ("一份一百二十万的园区服务合同，八条条款。每条右上角都挂着状态，改哪儿、能不能改，一眼就能看出来。", 0.5),
    ("顶上这一行，是事实清点：九项事实，四项已确认，五项待确认。", 0.5),
    ("待确认，不是我们没写，是材料里确实没定。比如乙方全称，两封邮件都只说，还在核对。", 0.4),
    ("待确认的东西，绝不埋进正文，当既成事实。", 0.9),

    ("看这一条。首付款比例：合同版本一，写百分之五十；版本二，写百分之八十；财务的聊天里又说，先别按八十当审批条件。", 0.45),
    ("系统不替你拍板。它把两个口径并排放着，标黄，按对甲方风险更低的口径定稿，另一个，列为谈判项。", 0.45),
    ("右边展开，就是为什么：依据哪一条材料，法条是第几条。每条结论，都能点回原句、原文件、原时间。", 0.9),

    ("证据链默认只显示出处、人物、时间。", 0.4),
    ("同一件事的重复说法，会自动合并到最后一次出现那条下面。点开，能看到全部链条；为什么合并，也写着。", 0.8),

    ("换个场景会怎样？我把一份保密协议拖进去。", 0.45),
    ("五秒，场景和事实清单，整套重建。现在要确认的，变成了保密期限和甲方名称，而不是首付和附件。", 0.45),
    ("这就是，换一组材料，同一套判断逻辑重跑。不是套模板，是换数据复测。", 0.9),

    ("律师可以当场，把乙方全称补上。", 0.45),
    ("注意看：这一条事实，立刻从黄变绿。证据里多了一条，用户手动添加，带时间戳。谁在什么时候补的，全程留痕。", 0.9),

    ("每一次改动，都进版本页。", 0.4),
    ("撤回，不新增记录，只把那一次划掉，标已撤回，还能恢复。", 0.4),
    ("还有一个选项：撤回此次，但保留后续。只回退这一次，后面的修改，全留着。", 0.9),

    ("最后，导出 Word。条款、来源、法条、风险，全都在里面。", 0.45),
    ("离线也能跑。没有 Key，也有完整批注，因为缓存随包走。", 0.5),
    ("ContractTrace，把判断权，还给人。", 0.9),
]


async def tts(text, path):
    c = edge_tts.Communicate(text, VOICE, rate=RATE, pitch=PITCH)
    await c.save(path)


def ff(*args):
    r = subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-hide_banner", "-loglevel", "error", *args],
                       capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError(r.stderr)


def make_silence(dur, path):
    ff("-f", "lavfi", "-i", "anullsrc=r=24000:cl=mono", "-t", f"{dur:.2f}",
       "-c:a", "libmp3lame", "-b:a", "48k", path)


async def main():
    segdir = os.path.join(HERE, "seg")
    os.makedirs(segdir, exist_ok=True)
    parts = []
    lead = os.path.join(segdir, "sil_0.30.mp3")
    make_silence(0.30, lead)
    parts.append(lead)
    for i, (text, gap) in enumerate(SEGMENTS, 1):
        p = os.path.join(segdir, f"seg_{i:02d}.mp3")
        await tts(text, p)
        parts.append(p)
        sil = os.path.join(segdir, f"sil_{gap:.2f}.mp3")
        if not os.path.exists(sil):
            make_silence(gap, sil)
        parts.append(sil)
        print(f"[{i}/{len(SEGMENTS)}] {text[:24]}...")
    lst = os.path.join(segdir, "list.txt")
    with open(lst, "w", encoding="utf-8") as f:
        for p in parts:
            f.write("file '%s'\n" % p.replace("\\", "/"))
    ff("-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", "-b:a", "48k", OUT)
    print("OUT:", OUT)


asyncio.run(main())
