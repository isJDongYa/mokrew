# Images, audio and video

Choose a model that can read the media you attach. In **Settings → Model providers**, open the provider and configure multimodal inputs, outputs and tool calls for each model.

## Read media

Previewing a local file does not send it to a model. When an agent needs a reference, it can call `image_view`, `audio_listen` or `video_watch`. Use `media_inspect` for tracks, time bases and frame indices.

Frame, track, channel and sample indices start at zero. Ranges include the start and exclude the end. Video uses presentation order. Audio uses the original sample rate. Narrow the range if a request exceeds the default 14 MiB batch limit.

## Generate images or speech

The session uses its current model unless you select a dedicated image or audio generator. A dedicated model receives the generation instructions and explicitly selected reference images. A speech synthesis endpoint reads the supplied text. Video supports reading and analysis.

Results stay on the runtime host. Open an image to enlarge it or press play for audio. Download the result, save it to the workspace or attach it to another message.

## Check the provider

| Protocol | Audio and video input | Generation |
| --- | --- | --- |
| Gemini GenerateContent | Inline audio, video and soundtracks | Model-native images or audio |
| OpenAI Chat Completions | `input_audio` and, where supported, `video_url` | Audio, compatible image replies or dedicated endpoints |
| OpenAI Responses | Individual frames or local analysis | Built-in image generation or dedicated endpoints |
| Anthropic Messages | Individual frames or local analysis | Another configured generator |

Support varies by provider and model. Dedicated image and speech endpoints use `/images/generations` and `/audio/speech`. If the service responds with HTTP 202 and a same-origin status URL, Mokrew checks the original job. It does not resubmit an uncertain generation request automatically.

## Prepare the host

Install `ffmpeg` and `ffprobe` on the runtime host for audio, video or image resizing. Video clips require `libx264`. Use `PATH` or set `MOKREW_FFMPEG` and `MOKREW_FFPROBE`. With SSH, configure the remote machine. Original-size images and direct model output do not require FFmpeg.
