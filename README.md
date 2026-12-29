# pptx-narrated-video

Fast tools for teachers who record **narrated PowerPoint lectures**: put audio on slides, turn the deck into an MP4, and shrink the result. Windows + desktop PowerPoint + ffmpeg.

أدوات سريعة للمعلمين الذين يسجّلون محاضرات PowerPoint بصوتهم: دمج الصوت في الشرائح، تحويل العرض إلى فيديو MP4، وتصغير حجم الفيديو.

## What it does

| Page | What happens |
|---|---|
| **Merge audio** | One audio file per slide is matched automatically (by order or by the number in the file name) and embedded in a *copy* of the presentation. Any audio or video format works (mp3, wav, m4a, mp4, ogg…); files PowerPoint can't use are converted. Or skip the merge and make the video directly (fastest). |
| **Export video** | Slides are rendered as images, narration and timings are read from the file, ffmpeg builds the MP4. Batch and folder capable, with progress bars. |
| **Compress video** | Much smaller MP4s with the same look and clear voice. Falls back to several repair methods for difficult recordings. |
| **Settings** | Video/audio quality, interface size, light/dark theme, and a **Logs** panel with copyable errors (also saved in `~/.pptx_fast.log`). |

Limits: slides are exported as still images (no animations, transitions or embedded video).

## Install

```
pip install -r requirements.txt
```

Install [ffmpeg](https://www.gyan.dev/ffmpeg/builds/) (the *essentials* build is enough) and either put `ffmpeg.exe` next to `pptx_fast.py`, add it to `PATH`, or point to it in Settings.

## Use

```
python pptx_fast.py                                   # window
python pptx_fast.py in.pptx out.mp4                   # one file
python pptx_fast.py --batch in_folder out_folder --workers 2
python pptx_fast.py merge deck.pptx audio_folder -o deck_narrated.pptx
python pptx_fast.py merge deck.pptx audio_folder --video-only lecture.mp4
python pptx_fast.py compress lecture.mp4 --level normal
```

`legacy/pptx_video.py` is the first version, which uses PowerPoint's own *Create a Video* (slower).

## Tips

* Name audio files `01`, `02`, `03`… so they sort correctly.
* Narration at 64 kbps mono sounds the same as 128 kbps stereo for a voice and is half the size (Settings → Audio).
* Originals are never modified; results are written as new files.
