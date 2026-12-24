/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <jpeglib.h>

/* Build with libjpeg-turbo 3.1.4. Both encoding and decoding use the C API. */
static const unsigned char swatches[][4] = {
  { 24, 67, 141, 18 }, { 153, 47, 38, 50 },
  { 56, 135, 60, 30 }, { 29, 21, 80, 103 }
};

static int encode(int ycck, int adobe) {
  struct jpeg_error_mgr errors;
  struct jpeg_compress_struct writer;
  writer.err = jpeg_std_error(&errors);
  jpeg_create_compress(&writer);
  jpeg_stdio_dest(&writer, stdout);
  writer.image_width = 32;
  writer.image_height = 32;
  writer.input_components = 4;
  writer.in_color_space = JCS_CMYK;
  jpeg_set_defaults(&writer);
  jpeg_set_colorspace(&writer, ycck ? JCS_YCCK : JCS_CMYK);
  jpeg_set_quality(&writer, 100, TRUE);
  writer.write_Adobe_marker = adobe;
  writer.write_JFIF_header = FALSE;
  for (int i = 0; i < writer.num_components; i++) {
    writer.comp_info[i].h_samp_factor = 1;
    writer.comp_info[i].v_samp_factor = 1;
  }
  jpeg_start_compress(&writer, TRUE);
  while (writer.next_scanline < writer.image_height) {
    unsigned char scanline[32 * 4];
    for (int x = 0; x < 32; x++) {
      int patch = 2 * (writer.next_scanline >= 16) + (x >= 16);
      memcpy(scanline + x * 4, swatches[patch], 4);
    }
    JSAMPROW row = scanline;
    jpeg_write_scanlines(&writer, &row, 1);
  }
  jpeg_finish_compress(&writer);
  jpeg_destroy_compress(&writer);
  return 0;
}

static int decode(int forced) {
  struct jpeg_error_mgr errors;
  struct jpeg_decompress_struct reader;
  reader.err = jpeg_std_error(&errors);
  jpeg_create_decompress(&reader);
  jpeg_stdio_src(&reader, stdin);
  jpeg_read_header(&reader, TRUE);
  if (reader.num_components != 4 || reader.image_width != 32 || reader.image_height != 32) {
    jpeg_destroy_decompress(&reader);
    return 2;
  }
  if (forced >= 0) reader.jpeg_color_space = forced ? JCS_YCCK : JCS_CMYK;
  reader.out_color_space = JCS_CMYK;
  jpeg_start_decompress(&reader);
  while (reader.output_scanline < reader.output_height) {
    unsigned char scanline[32 * 4];
    JSAMPROW row = scanline;
    jpeg_read_scanlines(&reader, &row, 1);
    if (fwrite(scanline, 1, sizeof(scanline), stdout) != sizeof(scanline)) {
      jpeg_destroy_decompress(&reader);
      return 3;
    }
  }
  jpeg_finish_decompress(&reader);
  jpeg_destroy_decompress(&reader);
  return 0;
}

int main(int argc, char **argv) {
  if (argc == 4 && !strcmp(argv[1], "encode")) return encode(atoi(argv[2]), atoi(argv[3]));
  if (argc == 3 && !strcmp(argv[1], "decode")) return decode(atoi(argv[2]));
  return 2;
}
