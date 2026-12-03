"""Build Google Slides batchUpdate requests after importing a report PPTX.

Read a presentations.get response from stdin and write the batch request body
to stdout. Apply it to the same presentation.
"""
import json
import sys

DEFAULT_COLOR = {"opaqueColor": {"rgbColor": {
    "red": 18 / 255, "green": 18 / 255, "blue": 18 / 255,
}}}


def shape_requests(elements):
    for element in elements:
        for request in shape_requests(element.get("elementGroup", {}).get("children", [])):
            yield request
        text_elements = element.get("shape", {}).get("text", {}).get("textElements", [])
        runs = [entry for entry in text_elements if "textRun" in entry]
        position = 0
        for entry in runs:
            run = entry["textRun"]
            start = entry.get("startIndex", position)
            position = entry.get("endIndex", start + len(run["content"].encode("utf-16-le")) // 2)
            style = run.get("style", {})
            if not style.get("link") or start == position:
                continue
            color = next((
                candidate["textRun"]["style"]["foregroundColor"]
                for candidate in runs
                if candidate["textRun"]["content"].strip()
                and not candidate["textRun"].get("style", {}).get("link")
                and candidate["textRun"].get("style", {}).get("fontSize") == style.get("fontSize")
                and candidate["textRun"].get("style", {}).get("foregroundColor")
            ), DEFAULT_COLOR)
            yield {"updateTextStyle": {
                "objectId": element["objectId"],
                "textRange": {"type": "FIXED_RANGE", "startIndex": start, "endIndex": position},
                "style": {"foregroundColor": color, "underline": False},
                "fields": "foregroundColor,underline",
            }}


def batch_body(presentation):
    requests = [request for slide in presentation["slides"]
                for request in shape_requests(slide.get("pageElements", []))]
    body = {"requests": requests}
    if presentation.get("revisionId"):
        body["writeControl"] = {"requiredRevisionId": presentation["revisionId"]}
    return body


if __name__ == "__main__":
    json.dump(batch_body(json.load(sys.stdin)), sys.stdout, ensure_ascii=False)
    print()
