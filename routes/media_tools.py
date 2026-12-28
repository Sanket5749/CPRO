from flask import Blueprint, request, send_file

from media_converters import convert_animated_media


bp = Blueprint("media_tools", __name__)


def _convert_upload(input_suffix, output_suffix, download_name, mimetype):
    file = request.files.get("file")
    if not file or file.filename == "":
        return "No media file selected", 400

    try:
        output = convert_animated_media(file, input_suffix, output_suffix)
        return send_file(
            output,
            as_attachment=True,
            download_name=download_name,
            mimetype=mimetype,
        )
    except TimeoutError as error:
        return str(error), 408
    except ValueError as error:
        return str(error), 400
    except Exception as error:
        return f"Error converting media: {error}", 500


@bp.route("/mp4-to-gif", methods=["POST"])
def mp4_to_gif():
    return _convert_upload(".mp4", ".gif", "converted.gif", "image/gif")


@bp.route("/mp4-to-sticker", methods=["POST"])
def mp4_to_sticker():
    return _convert_upload(".mp4", ".webp", "converted.webp", "image/webp")


@bp.route("/gif-to-sticker", methods=["POST"])
def gif_to_sticker():
    return _convert_upload(".gif", ".webp", "converted.webp", "image/webp")


@bp.route("/sticker-to-gif", methods=["POST"])
def sticker_to_gif():
    return _convert_upload(".webp", ".gif", "converted.gif", "image/gif")
