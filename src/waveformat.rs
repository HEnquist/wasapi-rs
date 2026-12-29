use crate::bindings::{
    KSDATAFORMAT_SUBTYPE_IEEE_FLOAT, KSDATAFORMAT_SUBTYPE_PCM, WAVE_FORMAT_EXTENSIBLE,
    WAVE_FORMAT_IEEE_FLOAT, WAVE_FORMAT_PCM, WAVEFORMATEX, WAVEFORMATEXTENSIBLE,
    WAVEFORMATEXTENSIBLE_0, typed_consts,
};
use std::ffi::c_void;
use std::fmt;
use std::hash::{Hash, Hasher};

// The channel positions as `u32`, which is the type of a channel mask.
// The metadata gives them as `i32`.
typed_consts!(
    u32,
    concat!(
        "One of the [18 defined channel positions]",
        "(https://learn.microsoft.com/en-us/windows/win32/api/mmreg/ns-mmreg-waveformatextensible)",
        " of a channel mask, see [make_channelmasks] for how to use them."
    );
    SPEAKER_BACK_CENTER,
    SPEAKER_BACK_LEFT,
    SPEAKER_BACK_RIGHT,
    SPEAKER_FRONT_CENTER,
    SPEAKER_FRONT_LEFT,
    SPEAKER_FRONT_LEFT_OF_CENTER,
    SPEAKER_FRONT_RIGHT,
    SPEAKER_FRONT_RIGHT_OF_CENTER,
    SPEAKER_LOW_FREQUENCY,
    SPEAKER_SIDE_LEFT,
    SPEAKER_SIDE_RIGHT,
    SPEAKER_TOP_BACK_CENTER,
    SPEAKER_TOP_BACK_LEFT,
    SPEAKER_TOP_BACK_RIGHT,
    SPEAKER_TOP_CENTER,
    SPEAKER_TOP_FRONT_CENTER,
    SPEAKER_TOP_FRONT_LEFT,
    SPEAKER_TOP_FRONT_RIGHT,
);

use crate::{SampleType, WasapiError, WasapiRes};

// Definitions from ksmedia.h of the windows sdk.
// Covers 1, 2, 4, 6 and 8 channels.
const KSAUDIO_SPEAKER_MONO: u32 = SPEAKER_FRONT_CENTER;
const KSAUDIO_SPEAKER_STEREO: u32 = SPEAKER_FRONT_LEFT | SPEAKER_FRONT_RIGHT;
const KSAUDIO_SPEAKER_QUAD: u32 =
    SPEAKER_FRONT_LEFT | SPEAKER_FRONT_RIGHT | SPEAKER_BACK_LEFT | SPEAKER_BACK_RIGHT;
const KSAUDIO_SPEAKER_SURROUND: u32 =
    SPEAKER_FRONT_LEFT | SPEAKER_FRONT_RIGHT | SPEAKER_FRONT_CENTER | SPEAKER_BACK_CENTER;

// Marked as obsolete in ksmedia.h, kept for compatibility
const KSAUDIO_SPEAKER_5POINT1: u32 = SPEAKER_FRONT_LEFT
    | SPEAKER_FRONT_RIGHT
    | SPEAKER_FRONT_CENTER
    | SPEAKER_LOW_FREQUENCY
    | SPEAKER_BACK_LEFT
    | SPEAKER_BACK_RIGHT;
const KSAUDIO_SPEAKER_7POINT1: u32 = SPEAKER_FRONT_LEFT
    | SPEAKER_FRONT_RIGHT
    | SPEAKER_FRONT_CENTER
    | SPEAKER_LOW_FREQUENCY
    | SPEAKER_BACK_LEFT
    | SPEAKER_BACK_RIGHT
    | SPEAKER_FRONT_LEFT_OF_CENTER
    | SPEAKER_FRONT_RIGHT_OF_CENTER;

// Recommended 6 and 8 channel layouts from ksmedia.h
const KSAUDIO_SPEAKER_5POINT1_SURROUND: u32 = SPEAKER_FRONT_LEFT
    | SPEAKER_FRONT_RIGHT
    | SPEAKER_FRONT_CENTER
    | SPEAKER_LOW_FREQUENCY
    | SPEAKER_SIDE_LEFT
    | SPEAKER_SIDE_RIGHT;
const KSAUDIO_SPEAKER_7POINT1_SURROUND: u32 = SPEAKER_FRONT_LEFT
    | SPEAKER_FRONT_RIGHT
    | SPEAKER_FRONT_CENTER
    | SPEAKER_LOW_FREQUENCY
    | SPEAKER_BACK_LEFT
    | SPEAKER_BACK_RIGHT
    | SPEAKER_SIDE_LEFT
    | SPEAKER_SIDE_RIGHT;

// Custom layouts for 3, 5 and 7 channels, not part of ksmedia.h
const CUSTOM_SPEAKER_2POINT1: u32 = KSAUDIO_SPEAKER_STEREO | SPEAKER_LOW_FREQUENCY;
const CUSTOM_SPEAKER_4POINT1: u32 = KSAUDIO_SPEAKER_QUAD | SPEAKER_LOW_FREQUENCY;
const CUSTOM_SPEAKER_4POINT1_SURROUND: u32 = KSAUDIO_SPEAKER_SURROUND | SPEAKER_LOW_FREQUENCY;
const CUSTOM_SPEAKER_6POINT1: u32 = KSAUDIO_SPEAKER_5POINT1 | SPEAKER_BACK_CENTER;
const CUSTOM_SPEAKER_6POINT1_SURROUND: u32 = KSAUDIO_SPEAKER_5POINT1_SURROUND | SPEAKER_BACK_CENTER;

/// The `cbSize` of a WAVEFORMATEXTENSIBLE, the number of bytes after the WAVEFORMATEX part.
const EXTENSIBLE_CB_SIZE: u16 =
    (size_of::<WAVEFORMATEXTENSIBLE>() - size_of::<WAVEFORMATEX>()) as u16;

/// Struct wrapping a [WAVEFORMATEXTENSIBLE](https://docs.microsoft.com/en-us/windows/win32/api/mmreg/ns-mmreg-waveformatextensible) format descriptor.
///
/// The fields are read through the getters, and [WaveFormat::as_raw] gives a pointer
/// to the whole structure.
#[derive(Clone)]
pub struct WaveFormat {
    pub(crate) wave_fmt: WAVEFORMATEXTENSIBLE,
}

impl fmt::Debug for WaveFormat {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("WaveFormat")
            .field("nAvgBytesPerSec", &{ self.wave_fmt.Format.nAvgBytesPerSec })
            .field("cbSize", &{ self.wave_fmt.Format.cbSize })
            .field("nBlockAlign", &{ self.wave_fmt.Format.nBlockAlign })
            .field("wBitsPerSample", &{ self.wave_fmt.Format.wBitsPerSample })
            .field("nSamplesPerSec", &{ self.wave_fmt.Format.nSamplesPerSec })
            .field("wFormatTag", &{ self.wave_fmt.Format.wFormatTag })
            .field("wValidBitsPerSample", &unsafe {
                self.wave_fmt.Samples.wValidBitsPerSample
            })
            .field("SubFormat", &{ self.wave_fmt.SubFormat })
            .field("nChannel", &{ self.wave_fmt.Format.nChannels })
            .field("dwChannelMask", &{ self.wave_fmt.dwChannelMask })
            .finish()
    }
}

/// A short human readable summary, for example `Int 24/32 bit, 2 channels, 48000 Hz, mask 0x3`.
///
/// The bit depth is given as valid bits over stored bits.
/// A sub format other than integer or float is shown as `Unknown`.
impl fmt::Display for WaveFormat {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self.get_subformat() {
            Ok(sample_type) => write!(f, "{sample_type}")?,
            Err(_) => write!(f, "Unknown")?,
        }
        write!(
            f,
            " {}/{} bit, {} channels, {} Hz, mask {:#x}",
            self.get_validbitspersample(),
            self.get_bitspersample(),
            self.get_nchannels(),
            self.get_samplespersec(),
            self.get_dwchannelmask(),
        )
    }
}

impl PartialEq for WaveFormat {
    fn eq(&self, other: &Self) -> bool {
        ({ self.wave_fmt.Format.wFormatTag } == { other.wave_fmt.Format.wFormatTag })
            && { self.wave_fmt.Format.nChannels } == { other.wave_fmt.Format.nChannels }
            && { self.wave_fmt.Format.nSamplesPerSec } == { other.wave_fmt.Format.nSamplesPerSec }
            && { self.wave_fmt.Format.nAvgBytesPerSec } == { other.wave_fmt.Format.nAvgBytesPerSec }
            && { self.wave_fmt.Format.nBlockAlign } == { other.wave_fmt.Format.nBlockAlign }
            && { self.wave_fmt.Format.wBitsPerSample } == { other.wave_fmt.Format.wBitsPerSample }
            && { self.wave_fmt.Format.cbSize } == { other.wave_fmt.Format.cbSize }
            && unsafe { self.wave_fmt.Samples.wValidBitsPerSample }
                == unsafe { other.wave_fmt.Samples.wValidBitsPerSample }
            && { self.wave_fmt.dwChannelMask } == { other.wave_fmt.dwChannelMask }
            && { self.wave_fmt.SubFormat } == { other.wave_fmt.SubFormat }
    }
}

impl Eq for WaveFormat {}

impl Hash for WaveFormat {
    fn hash<H: Hasher>(&self, state: &mut H) {
        { self.wave_fmt.Format.wFormatTag }.hash(state);
        { self.wave_fmt.Format.nChannels }.hash(state);
        { self.wave_fmt.Format.nSamplesPerSec }.hash(state);
        { self.wave_fmt.Format.nAvgBytesPerSec }.hash(state);
        { self.wave_fmt.Format.nBlockAlign }.hash(state);
        { self.wave_fmt.Format.wBitsPerSample }.hash(state);
        { self.wave_fmt.Format.cbSize }.hash(state);
        unsafe { self.wave_fmt.Samples.wValidBitsPerSample }.hash(state);
        { self.wave_fmt.dwChannelMask }.hash(state);
        { self.wave_fmt.SubFormat }.hash(state);
    }
}

impl WaveFormat {
    /// Parse a potentially unaligned byte slice containing a WAVEFORMATEX or WAVEFORMATEXTENSIBLE.
    pub fn parse_from_blob_bytes(blob: &[u8]) -> WasapiRes<Self> {
        if blob.len() < size_of::<WAVEFORMATEX>() {
            return Err(WasapiError::UnsupportedFormat);
        }

        let waveformatex: WAVEFORMATEX = unsafe { std::ptr::read_unaligned(blob.as_ptr().cast()) };

        let declared_size = size_of::<WAVEFORMATEX>() + waveformatex.cbSize as usize;
        if waveformatex.wFormatTag == WAVE_FORMAT_EXTENSIBLE && blob.len() < declared_size {
            return Err(WasapiError::UnsupportedFormat);
        }

        // SAFETY: The blob holds everything that parse reads, and both structs are packed,
        // so any alignment will do.
        unsafe { Self::parse(blob.as_ptr().cast()) }
    }

    /// Parse a [WAVEFORMATEX](https://docs.microsoft.com/en-us/previous-versions/dd757713(v=vs.85)) structure and
    /// return a [WaveFormat] instance. If the underlying structure is a WAVEFORMATEXTENSIBLE, as specified by
    /// wFormatTag, then use as-is. If not, assume it is only a WAVEFORMATEX structure.
    ///
    /// Use [WaveFormat::parse_from_blob_bytes] instead when the format is available as a byte slice.
    ///
    /// The pointer is untyped, like the other raw accessors of this crate,
    /// so that it can come from any Windows bindings, see [WaveFormat::as_raw].
    ///
    /// # Safety
    /// `waveformatex` must be non-null, properly aligned, and valid for reads of
    /// `size_of::<WAVEFORMATEX>() + cbSize` bytes, where `cbSize` is the value in the header.
    /// A pointer returned by WASAPI, for example from `GetMixFormat`, meets this.
    /// A pointer to a lone `WAVEFORMATEX` does not, when the format tag says extensible.
    pub unsafe fn parse(waveformatex: *const c_void) -> WasapiRes<Self> {
        let waveformatex = waveformatex.cast::<WAVEFORMATEX>();
        // SAFETY: The caller guarantees that the pointer is valid for reads of at least a WAVEFORMATEX.
        let header = unsafe { std::ptr::read(waveformatex) };
        if header.wFormatTag == WAVE_FORMAT_EXTENSIBLE {
            if header.cbSize < EXTENSIBLE_CB_SIZE {
                return Err(WasapiError::UnsupportedFormat);
            }
            // SAFETY: The size check passed, and the caller guarantees that the pointer is valid
            // for reads of the size given by cbSize, so it covers a full WAVEFORMATEXTENSIBLE.
            let mut wave_fmt =
                unsafe { std::ptr::read(waveformatex.cast::<WAVEFORMATEXTENSIBLE>()) };
            // A larger struct, such as WAVEFORMATEXTENSIBLE_IEC61937, is cut short here,
            // and the size must match what is kept.
            wave_fmt.Format.cbSize = EXTENSIBLE_CB_SIZE;
            return Ok(WaveFormat { wave_fmt });
        }
        Self::from_waveformatex(header)
    }

    /// Build a [WAVEFORMATEXTENSIBLE](https://docs.microsoft.com/en-us/windows/win32/api/mmreg/ns-mmreg-waveformatextensible) struct for the given parameters.
    /// `channel_mask` is optional. If a mask is provided, it will be used. If not, a default mask will be created.
    /// This can be used to work around quirks for some device drivers.
    /// If the default is not accepted, try again using a zero mask, `Some(0)`,
    /// which assigns no speaker positions.
    /// See [make_channelmasks] for the masks that are worth trying, and in which order.
    pub fn new(
        storebits: usize,
        validbits: usize,
        sample_type: SampleType,
        samplerate: usize,
        channels: usize,
        channel_mask: Option<u32>,
    ) -> Self {
        let blockalign = channels * storebits / 8;
        let byterate = samplerate * blockalign;

        let wave_format = WAVEFORMATEX {
            cbSize: EXTENSIBLE_CB_SIZE,
            nAvgBytesPerSec: byterate as u32,
            nBlockAlign: blockalign as u16,
            nChannels: channels as u16,
            nSamplesPerSec: samplerate as u32,
            wBitsPerSample: storebits as u16,
            wFormatTag: WAVE_FORMAT_EXTENSIBLE,
        };
        let sample = WAVEFORMATEXTENSIBLE_0 {
            wValidBitsPerSample: validbits as u16,
        };
        let subformat = match sample_type {
            SampleType::Float => KSDATAFORMAT_SUBTYPE_IEEE_FLOAT,
            SampleType::Int => KSDATAFORMAT_SUBTYPE_PCM,
        };
        // Only max 18 mask channel positions are defined,
        // https://docs.microsoft.com/en-us/windows/win32/api/mmreg/ns-mmreg-waveformatextensible
        let mask = if let Some(given_mask) = channel_mask {
            given_mask
        } else {
            match channels {
                ch if ch <= 18 => {
                    // setting bit for each channel
                    (1 << ch) - 1
                }
                _ => 0,
            }
        };
        let wave_fmt = WAVEFORMATEXTENSIBLE {
            Format: wave_format,
            Samples: sample,
            SubFormat: subformat,
            dwChannelMask: mask,
        };
        WaveFormat { wave_fmt }
    }

    /// Create from a [WAVEFORMATEX](https://docs.microsoft.com/en-us/previous-versions/dd757713(v=vs.85)) structure
    pub(crate) fn from_waveformatex(wavefmt: WAVEFORMATEX) -> WasapiRes<Self> {
        let validbits = wavefmt.wBitsPerSample as usize;
        let blockalign = wavefmt.nBlockAlign as usize;
        let samplerate = wavefmt.nSamplesPerSec as usize;
        let formattag = wavefmt.wFormatTag;
        let channels = wavefmt.nChannels as usize;
        let sample_type = match formattag {
            WAVE_FORMAT_PCM => SampleType::Int,
            WAVE_FORMAT_IEEE_FLOAT => SampleType::Float,
            _ => return Err(WasapiError::UnsupportedFormat),
        };
        let storebits = (8 * blockalign)
            .checked_div(channels)
            .ok_or(WasapiError::UnsupportedFormat)?;
        Ok(WaveFormat::new(
            storebits,
            validbits,
            sample_type,
            samplerate,
            channels,
            None,
        ))
    }

    /// Return a copy in the simpler [WAVEFORMATEX](https://docs.microsoft.com/en-us/previous-versions/dd757713(v=vs.85)) format.
    ///
    /// A WAVEFORMATEX has no `wValidBitsPerSample`, so it can only describe formats
    /// where the sample layout follows from `wBitsPerSample` alone.
    /// This holds for 8, 16, 32 and 64 bits when all bits are valid.
    /// A 24 bit sample can be stored either packed in three bytes,
    /// or padded in a four byte container, and the two cannot be told apart
    /// in a reliable way without `wValidBitsPerSample`.
    /// This method returns an error for any format that would be ambiguous.
    ///
    /// The returned value is still stored as a WAVEFORMATEXTENSIBLE, with `cbSize` set to zero
    /// so that only the WAVEFORMATEX part of it is passed on to Wasapi.
    /// The extensible fields are copied over unchanged, so that the accessors
    /// keep describing the same format as the original.
    pub fn to_waveformatex(&self) -> WasapiRes<Self> {
        let blockalign = self.wave_fmt.Format.nBlockAlign;
        let samplerate = self.wave_fmt.Format.nSamplesPerSec;
        let channels = self.wave_fmt.Format.nChannels;
        let byterate = self.wave_fmt.Format.nAvgBytesPerSec;
        let storebits = self.wave_fmt.Format.wBitsPerSample;
        let validbits = unsafe { self.wave_fmt.Samples.wValidBitsPerSample };
        if !matches!(storebits, 8 | 16 | 32 | 64) || validbits != storebits {
            return Err(WasapiError::UnsupportedFormat);
        }
        let sample_type = match self.wave_fmt.SubFormat {
            KSDATAFORMAT_SUBTYPE_IEEE_FLOAT => WAVE_FORMAT_IEEE_FLOAT,
            KSDATAFORMAT_SUBTYPE_PCM => WAVE_FORMAT_PCM,
            _ => return Err(WasapiError::UnsupportedFormat),
        };
        let wave_format = WAVEFORMATEX {
            cbSize: 0,
            nAvgBytesPerSec: byterate,
            nBlockAlign: blockalign,
            nChannels: channels,
            nSamplesPerSec: samplerate,
            wBitsPerSample: storebits,
            wFormatTag: sample_type,
        };
        let wave_fmt = WAVEFORMATEXTENSIBLE {
            Format: wave_format,
            Samples: WAVEFORMATEXTENSIBLE_0 {
                wValidBitsPerSample: validbits,
            },
            SubFormat: self.wave_fmt.SubFormat,
            dwChannelMask: self.wave_fmt.dwChannelMask,
        };
        Ok(WaveFormat { wave_fmt })
    }

    /// get a reference of type &WAVEFORMATEX, used internally
    pub(crate) fn as_waveformatex_ref(&self) -> &WAVEFORMATEX {
        &self.wave_fmt.Format
    }

    /// Returns a raw pointer to the format, for passing it to the parts of WASAPI
    /// that this crate does not wrap.
    ///
    /// It points to a
    /// [WAVEFORMATEXTENSIBLE](https://learn.microsoft.com/en-us/windows/win32/api/mmreg/ns-mmreg-waveformatextensible),
    /// which starts with a `WAVEFORMATEX`, so it can be cast to a pointer to either.
    /// A format from [WaveFormat::to_waveformatex] has `cbSize` set to zero,
    /// and is then only a `WAVEFORMATEX` to whoever reads it.
    ///
    /// The pointer is borrowed, and stays valid only as long as the [WaveFormat] does.
    pub fn as_raw(&self) -> *const c_void {
        std::ptr::from_ref(&self.wave_fmt).cast()
    }

    /// Read nBlockAlign.
    pub fn get_blockalign(&self) -> u32 {
        self.wave_fmt.Format.nBlockAlign as u32
    }

    /// Read nAvgBytesPerSec.
    pub fn get_avgbytespersec(&self) -> u32 {
        self.wave_fmt.Format.nAvgBytesPerSec
    }

    /// Read wBitsPerSample.
    pub fn get_bitspersample(&self) -> u16 {
        self.wave_fmt.Format.wBitsPerSample
    }

    /// Read wValidBitsPerSample.
    pub fn get_validbitspersample(&self) -> u16 {
        unsafe { self.wave_fmt.Samples.wValidBitsPerSample }
    }

    /// Read nSamplesPerSec.
    pub fn get_samplespersec(&self) -> u32 {
        self.wave_fmt.Format.nSamplesPerSec
    }

    /// Read nChannels.
    pub fn get_nchannels(&self) -> u16 {
        self.wave_fmt.Format.nChannels
    }

    /// Read dwChannelMask.
    ///
    /// The mask is a bit field of channel positions,
    /// see [make_channelmasks] for how to read one.
    pub fn get_dwchannelmask(&self) -> u32 {
        self.wave_fmt.dwChannelMask
    }

    /// Read SubFormat.
    pub fn get_subformat(&self) -> WasapiRes<SampleType> {
        let subfmt = match self.wave_fmt.SubFormat {
            KSDATAFORMAT_SUBTYPE_IEEE_FLOAT => SampleType::Float,
            KSDATAFORMAT_SUBTYPE_PCM => SampleType::Int,
            _ => return Err(WasapiError::UnsupportedSubformat(self.wave_fmt.SubFormat)),
        };
        Ok(subfmt)
    }
}

/// Return a vector with suggested channel masks for the given number of channels.
///
/// Channel masks are one of the more awkward corners of Wasapi.
/// A mask is meant to describe where the channels are supposed to end up,
/// but in exclusive mode it also decides whether the device accepts the format at all,
/// and drivers do not agree on which masks are acceptable.
/// Since there is no way of asking a device what it wants,
/// finding a mask it likes comes down to trying them until one is accepted.
///
/// This function gives the list worth trying for a channel count,
/// sorted according to how likely they are to be accepted, with the most likely first.
/// The masks are the recommended layouts from ksmedia.h where there is one,
/// then a simple mask with the lowest bits set, and last a zero mask.
///
/// The zero mask at the end is a special case.
/// It assigns no speaker positions at all, `KSAUDIO_SPEAKER_DIRECTOUT` in ksmedia.h,
/// and leaves it unspecified where the channels are meant to end up.
/// It is last because few devices accept it, so it is only worth trying
/// when nothing else works, but for some devices it is the only one that works.
/// Which mask a device accepts can also differ between its channel counts,
/// so a mask that was accepted for two channels is no promise for six.
///
/// A mask is a bit field of channel positions, so one is built by or-ing
/// the [SPEAKER_FRONT_LEFT] and friends constants together,
/// and a position is tested for with an and.
/// Build one yourself to ask a device about a layout that is not in the list.
///
/// The samples of a frame come in the order the positions are defined,
/// which is the order of the bits from the least significant one and up,
/// no matter in which order the mask was written.
///
/// ```
/// use wasapi::{make_channelmasks, SPEAKER_FRONT_CENTER, SPEAKER_FRONT_LEFT,
///              SPEAKER_FRONT_RIGHT, SPEAKER_LOW_FREQUENCY};
///
/// // Every position is a single bit, and they are numbered in the order
/// // the samples of a frame come in. These are the four lowest ones.
/// assert_eq!(SPEAKER_FRONT_LEFT, 0x1);
/// assert_eq!(SPEAKER_FRONT_RIGHT, 0x2);
/// assert_eq!(SPEAKER_FRONT_CENTER, 0x4);
/// assert_eq!(SPEAKER_LOW_FREQUENCY, 0x8);
///
/// // The most likely layout for three channels is 2.1.
/// let mask = make_channelmasks(3)[0];
/// assert_eq!(mask, SPEAKER_FRONT_LEFT | SPEAKER_FRONT_RIGHT | SPEAKER_LOW_FREQUENCY);
/// assert_eq!(mask, 0xb);
///
/// // Ask which positions it holds.
/// assert!(mask & SPEAKER_LOW_FREQUENCY != 0);
/// assert!(mask & SPEAKER_FRONT_CENTER == 0);
///
/// // The number of positions is the number of channels of the format.
/// // This layout skips the center channel, so the subwoofer bit 0x8 is the
/// // highest of the three, and its sample is the last one of a frame.
/// assert_eq!(mask.count_ones(), 3);
/// ```
pub fn make_channelmasks(channels: usize) -> Vec<u32> {
    match channels {
        1 => vec![KSAUDIO_SPEAKER_MONO, make_simple_channelmask(channels), 0],
        2 => vec![KSAUDIO_SPEAKER_STEREO, 0],
        3 => vec![CUSTOM_SPEAKER_2POINT1, make_simple_channelmask(channels), 0],
        4 => vec![
            KSAUDIO_SPEAKER_QUAD,
            KSAUDIO_SPEAKER_SURROUND,
            make_simple_channelmask(channels),
            0,
        ],
        5 => vec![
            CUSTOM_SPEAKER_4POINT1,
            CUSTOM_SPEAKER_4POINT1_SURROUND,
            make_simple_channelmask(channels),
            0,
        ],
        6 => vec![
            KSAUDIO_SPEAKER_5POINT1_SURROUND,
            KSAUDIO_SPEAKER_5POINT1,
            make_simple_channelmask(channels),
            0,
        ],
        7 => vec![
            CUSTOM_SPEAKER_6POINT1_SURROUND,
            CUSTOM_SPEAKER_6POINT1,
            make_simple_channelmask(channels),
            0,
        ],
        8 => vec![
            KSAUDIO_SPEAKER_7POINT1_SURROUND,
            KSAUDIO_SPEAKER_7POINT1,
            make_simple_channelmask(channels),
            0,
        ],
        9..=18 => vec![make_simple_channelmask(channels), 0],
        _ => vec![0],
    }
}

/// Make a simple channel mask by adding the correct number of bits.
/// Above the 18 channel positions [that are defined](https://docs.microsoft.com/en-us/windows/win32/api/mmreg/ns-mmreg-waveformatextensible)
/// it returns a zero, which is the only option left for such formats,
/// since there are no positions to assign, see [make_channelmasks].
pub fn make_simple_channelmask(channels: usize) -> u32 {
    match channels {
        1..=18 => {
            // setting bit for each channel
            (1 << channels) - 1
        }
        _ => 0,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn convert_unambiguous_formats() {
        for (storebits, sample_type, formattag) in [
            (8, SampleType::Int, WAVE_FORMAT_PCM),
            (16, SampleType::Int, WAVE_FORMAT_PCM),
            (32, SampleType::Int, WAVE_FORMAT_PCM),
            (32, SampleType::Float, WAVE_FORMAT_IEEE_FLOAT),
            (64, SampleType::Float, WAVE_FORMAT_IEEE_FLOAT),
        ] {
            let fmt = WaveFormat::new(storebits, storebits, sample_type, 48000, 2, None);
            let fmtex = fmt.to_waveformatex().unwrap();
            assert_eq!({ fmtex.wave_fmt.Format.wFormatTag }, formattag);
            assert_eq!({ fmtex.wave_fmt.Format.cbSize }, 0);
            assert_eq!(fmtex.get_bitspersample(), storebits as u16);
            assert_eq!(fmtex.get_blockalign(), fmt.get_blockalign());
            assert_eq!(fmtex.get_avgbytespersec(), fmt.get_avgbytespersec());
            // The accessors still describe the same format as the original.
            assert_eq!(fmtex.get_validbitspersample(), storebits as u16);
            assert_eq!(fmtex.get_subformat().unwrap(), sample_type);
            assert_eq!(fmtex.get_dwchannelmask(), fmt.get_dwchannelmask());
        }
    }

    #[test]
    fn refuse_converting_ambiguous_formats() {
        // The two 24 bit layouts, packed in three bytes and padded in four,
        // cannot be told apart without wValidBitsPerSample.
        let packed = WaveFormat::new(24, 24, SampleType::Int, 48000, 2, None);
        assert!(packed.to_waveformatex().is_err());
        let padded = WaveFormat::new(32, 24, SampleType::Int, 48000, 2, None);
        assert!(padded.to_waveformatex().is_err());
    }

    /// The bytes of a format, followed by `extra` more that `cbSize` accounts for.
    fn blob_of(format: &WaveFormat, extra: usize) -> Vec<u8> {
        let mut wave_fmt = format.wave_fmt;
        wave_fmt.Format.cbSize += extra as u16;
        let bytes: [u8; size_of::<WAVEFORMATEXTENSIBLE>()] =
            unsafe { std::mem::transmute(wave_fmt) };
        [bytes.as_slice(), &vec![0; extra]].concat()
    }

    #[test]
    fn a_larger_struct_is_cut_to_an_extensible() {
        // As large as a WAVEFORMATEXTENSIBLE_IEC61937.
        let format = WaveFormat::new(16, 16, SampleType::Int, 48000, 2, None);
        let blob = blob_of(&format, 12);
        assert_eq!(blob.len(), 52);
        let parsed = WaveFormat::parse_from_blob_bytes(&blob).unwrap();
        assert_eq!({ parsed.wave_fmt.Format.cbSize }, 22);
        assert_eq!(parsed, format);
        // A blob that is shorter than it claims is refused.
        assert!(WaveFormat::parse_from_blob_bytes(&blob[..51]).is_err());
    }

    #[test]
    fn a_format_without_channels_is_refused() {
        let format = WaveFormat::new(16, 16, SampleType::Int, 48000, 0, None);
        let blob = blob_of(&format.to_waveformatex().unwrap(), 0);
        assert!(WaveFormat::parse_from_blob_bytes(&blob).is_err());
    }
}
