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
use hayro_jbig2::{DecodeSettings, Globals, Page};
use qcms::{DataType, Intent, Profile, Transform};
use std::cell::RefCell;

const NOTICE: &[u8] = include_bytes!("../../../packages/growth.document.pdf/NOTICE");
#[used]
#[unsafe(link_section = "license")]
static LICENSE: [u8; NOTICE.len()] =
    *include_bytes!("../../../packages/growth.document.pdf/NOTICE");

// Each instance owns one image decode or a single profile/intent pair. The
// caller borrows the buffer until the next call. No host pointers cross Wasm.
thread_local! {
    static INPUT: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
    static PROFILE: RefCell<Option<(Transform, usize)>> = const { RefCell::new(None) };
}

#[unsafe(no_mangle)]
pub extern "C" fn input(length: usize) -> *mut u8 {
    INPUT.with_borrow_mut(|bytes| {
        bytes.resize(length, 0);
        bytes.as_mut_ptr()
    })
}

fn image(input: &[u8], split: usize, width: u32, height: u32, black: bool) -> Option<Vec<u8>> {
    let (global_bytes, data) = input.split_at_checked(split)?;
    let settings = DecodeSettings {
        memory_limit: Some(256 * 1024 * 1024),
        ..DecodeSettings::default()
    };
    let globals = if global_bytes.is_empty() {
        None
    } else {
        Some(Globals::new(global_bytes, &settings).ok()?)
    };
    let page = Page::new_embedded(data, globals.as_ref(), &settings).ok()?;
    if page.width() != width || page.height() != height {
        return None;
    }
    let bitmap = page.decode().ok()?;
    let stride = width.div_ceil(8) as usize;
    let mut output = Vec::with_capacity(stride.checked_mul(height as usize)?);
    // Hayro sets black bits. DeviceGray sets white bits, MSB first per row.
    for row in bitmap.rows() {
        output.extend(
            row.iter()
                .flat_map(|word| (!word).to_be_bytes())
                .take(stride),
        );
        if !width.is_multiple_of(8) {
            let padding = 0xffu8 >> (width % 8);
            let last = output.last_mut()?;
            *last = if black {
                *last & !padding
            } else {
                *last | padding
            };
        }
    }
    Some(output)
}

#[unsafe(no_mangle)]
pub extern "C" fn jbig2(globals: usize, width: u32, height: u32, black: bool) -> *const u8 {
    let bytes = INPUT.take();
    let Some(output) = image(&bytes, globals, width, height, black) else {
        return std::ptr::null();
    };
    let address = output.as_ptr();
    INPUT.replace(output);
    address
}

#[unsafe(no_mangle)]
pub extern "C" fn profile(channels: usize, intent: u32) -> bool {
    let format = match channels {
        1 => DataType::Gray8,
        3 => DataType::RGB8,
        4 => DataType::CMYK,
        _ => return false,
    };
    let intent = match intent {
        0 => Intent::Perceptual,
        1 => Intent::RelativeColorimetric,
        2 => Intent::Saturation,
        3 => Intent::AbsoluteColorimetric,
        _ => return false,
    };
    let Some(source) = Profile::new_from_slice(&INPUT.take(), false) else {
        return false;
    };
    let target = Profile::new_sRGB();
    let Some(transform) = Transform::new_to(&source, &target, format, DataType::RGB8, intent)
    else {
        return false;
    };
    PROFILE.set(Some((transform, channels)));
    true
}

#[unsafe(no_mangle)]
pub extern "C" fn rgb(a: u8, b: u8, c: u8, d: u8) -> u32 {
    PROFILE.with_borrow(|profile| {
        let (transform, channels) = profile.as_ref().expect("uninitialized ICC profile");
        let mut output = [0; 3];
        transform.convert(&[a, b, c, d][..*channels], &mut output);
        u32::from_be_bytes([0, output[0], output[1], output[2]])
    })
}

fn raster(output: Vec<u8>, expected: usize) -> *const u8 {
    if output.len() != expected {
        return std::ptr::null();
    }
    let address = output.as_ptr();
    INPUT.replace(output);
    address
}

// Decode the raw codestream. The enclosing PDF controls channel order, alpha
// association and the color space used to paint the resulting samples.
#[unsafe(no_mangle)]
pub extern "C" fn jpx(expected: usize) -> *const u8 {
    let data = INPUT.take();
    let settings = hayro_jpeg2000::DecodeSettings {
        resolve_palette_indices: false,
        strict: true,
        ..Default::default()
    };
    let Ok(image) = hayro_jpeg2000::Image::new(&data, &settings) else {
        return std::ptr::null();
    };
    let mut context = hayro_jpeg2000::DecoderContext::default();
    let Ok(decoded) = image.decode(&mut context) else {
        return std::ptr::null();
    };
    let Ok(pixels) = decoded.data_u8() else {
        return std::ptr::null();
    };
    raster(pixels, expected)
}

#[unsafe(no_mangle)]
pub extern "C" fn jpeg(expected: usize, channels: u8, transform: bool) -> *const u8 {
    use jpeg_decoder::ColorTransform;
    let data = INPUT.take();
    let mut decoder = jpeg_decoder::Decoder::new(&data[..]);
    decoder.set_max_decoding_buffer_size(expected);
    decoder.set_color_transform(match (channels, transform) {
        (1, _) => ColorTransform::Grayscale,
        (3, false) => ColorTransform::RGB,
        (3, true) => ColorTransform::YCbCr,
        (4, false) => ColorTransform::CMYK,
        (4, true) => ColorTransform::YCCK,
        _ => return std::ptr::null(),
    });
    let Ok(mut pixels) = decoder.decode() else {
        return std::ptr::null();
    };
    // Preserve PDF DeviceCMYK samples before applying the image Decode array.
    if channels == 4 {
        for byte in &mut pixels {
            *byte = !*byte;
        }
    }
    raster(pixels, expected)
}
