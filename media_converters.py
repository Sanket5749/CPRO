import io
import os
import subprocess
import tempfile

import imageio_ffmpeg


GIF_FILTER = (
    "[0:v]fps=12,"
    "scale=480:480:force_original_aspect_ratio=decrease:force_divisible_by=2,"
    "split[palette_source][video];"
    "[palette_source]palettegen=stats_mode=diff[palette];"
    "[video][palette]paletteuse=dither=bayer[animated]"
)
WEBP_FILTER = (
    "fps=15,"
    "scale=512:512:force_original_aspect_ratio=decrease:force_divisible_by=2"
)


def convert_animated_media(file, input_suffix, output_suffix):
    if output_suffix not in {".gif", ".webp"}:
        raise ValueError(f"Unsupported output format: {output_suffix}")

    ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()

    with tempfile.TemporaryDirectory() as temp_dir:
        input_path = os.path.join(temp_dir, f"input{input_suffix}")
        output_path = os.path.join(temp_dir, f"output{output_suffix}")
        file.save(input_path)

        command = [
            ffmpeg,
            "-hide_banner",
            "-loglevel",
            "error",
            "-nostdin",
            "-y",
            "-i",
            input_path,
        ]

        if output_suffix == ".gif":
            command.extend([
                "-filter_complex",
                GIF_FILTER,
                "-map",
                "[animated]",
                "-loop",
                "0",
            ])
        else:
            command.extend([
                "-vf",
                WEBP_FILTER,
                "-an",
                "-c:v",
                "libwebp_anim",
                "-pix_fmt",
                "yuva420p",
                "-quality",
                "80",
                "-compression_level",
                "6",
                "-loop",
                "0",
            ])

        command.extend(["-map_metadata", "-1", output_path])

        try:
            subprocess.run(
                command,
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=120,
            )
        except subprocess.TimeoutExpired as error:
            raise TimeoutError("Media conversion timed out. Try a shorter clip.") from error
        except subprocess.CalledProcessError as error:
            raise ValueError(
                "Could not convert this file. Check that it is a valid supported video, GIF, or WebP."
            ) from error

        if not os.path.isfile(output_path) or os.path.getsize(output_path) == 0:
            raise RuntimeError("Media conversion did not produce an output file.")

        with open(output_path, "rb") as converted_file:
            output = io.BytesIO(converted_file.read())

    output.seek(0)
    return output
