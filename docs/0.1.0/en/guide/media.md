# Images, audio and video

Ask an agent to read an image, summarize a recording or find a scene using both picture and sound. Support depends on the model, provider and media tools on the active host.

## Check model support

Under **Settings → Model providers**, find the active model and check its multimodal options. Match image, audio and video input and image or audio generation to what the provider supports. Test with a short, non-sensitive sample first.

Previewing a local file in the workbench alone keeps it local. Sending a reference may share images, audio or other content with the model provider for analysis.

## Choose a file and ask a specific question

Use `@` to select the material in your workspace and check the name. For longer recordings or videos, start with a short time range.

| Medium | What to ask | How to check |
| --- | --- | --- |
| Image | Read the time and place on this poster and flag anything unclear. | Zoom in on the original to verify dates, numbers and names. |
| Recording | List action items from the first two minutes, with owners and due dates. | Replay the parts that mention commitments or deadlines. |
| Video | Find where the product demo switches to a spreadsheet. Give the time and describe what is visible. | Jump to that time and check the picture against the audio. |

## Generate an image or speech

With a connection that supports generation, describe the picture or provide the exact words to read aloud. To use a dedicated generation model, choose image or audio generation in that model’s settings. Select any reference image explicitly and explain how to use it.

Click the returned image to inspect it or press play to listen. Download the result, save it to your workspace or reference it in a follow-up. Video features focus on reading and analysis.

## Troubleshoot unreadable media

Check support for that input type. Try a shorter clip or a smaller image. If the error names missing media tools, make `ffmpeg` and `ffprobe` available on the computer running the task. Over SSH, check the remote host.
