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
    ("这是 ContractTrace，赛题零一。", 0.5),
    ("律师拿到客户材料时，往往散在邮件、微信、电话纪要，和好几版合同里。同一件事，经常好几种说法。", 0.5),
    ("我们不替律师做决定。就是把，谁说了什么、哪两条打架、哪条能签，直接摆在同一屏上。", 0.9),

    ("你看这份一百二十万的园区服务合同，一共八条条款。每条右上角，都有状态：四条已确认，五条待确认。", 0.5),
    ("待确认，可不是漏看了，是材料里本来就没定下来。比如乙方全称，两封邮件都写着，还在核对。", 0.9),

    ("重点看这一条：合同第一版写首付百分之五十，第二版变成百分之八十，财务聊天里又说，先别按八十当审批条件。", 0.45),
    ("系统不会替你拍板。而是把两个口径并排放出来，标黄；默认先按对甲方风险低的口径定稿，另一个，留作谈判项。", 0.45),
    ("点开右边，能看到具体依据，和对应法条。", 0.9),

    ("证据链这边，默认只看出处、人物和时间。", 0.4),
    ("同一件事的重复说法，会合并到最后一次出现的那条下面。点开就能看全貌，连为什么合并，都写得明明白白。", 0.8),

    ("那换个场景呢？我把一份保密协议拖进来。", 0.45),
    ("场景和事实清单，整套都会重新搭一遍：现在要确认的，是保密期限和甲方名称，不再是首付和附件了。", 0.45),
    ("这就是我们说的，换数据复测。", 0.9),

    ("现在，律师当场把乙方全称补上。", 0.45),
    ("注意看，这条事实马上从黄变绿。证据里也多出一条，用户手动添加，带时间。谁补的、什么时候补的，全程留痕。", 0.9),

    ("每次改动，都会进版本页。", 0.4),
    ("点撤回，不会多出新记录，就是把那次划掉、标成已撤回，而且还能恢复。", 0.4),
    ("要是选另一个选项，撤回此次但保留后续，就只退回这一步；后面的修改，照样留着。", 0.9),

    ("最后，直接导出 Word。条款、来源、法条、风险，全都在里面。", 0.45),
    ("就算断网也能跑。没配 Key，也有完整批注，因为缓存，直接随包带好了。", 0.9),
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
