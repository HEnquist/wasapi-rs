// Play white noise in exclusive mode on the default output device.
//
// Shows how to handle the HRESULT errors that initializing an
// exclusive mode stream can return.
// Uses event driven timing mode, see the playnoise_exclusive_poll
// example for polling.

use rand::prelude::*;
use wasapi::*;

#[macro_use]
extern crate log;
use simplelog::*;

// Main loop
fn main() {
    let _ = SimpleLogger::init(
        LevelFilter::Debug,
        ConfigBuilder::new()
            .set_time_format_rfc3339()
            .set_time_offset_to_local()
            .unwrap()
            .build(),
    );

    windows_core::init_mta().unwrap();

    let enumerator = DeviceEnumerator::new().unwrap();

    let channels = 2;
    let device = enumerator.get_default_device(Direction::Render).unwrap();
    let mut audio_client = device.get_iaudioclient().unwrap();
    let desired_format = WaveFormat::new(24, 24, SampleType::Int, 48000, channels, None);

    // Make sure the format is supported, panic if not.
    let desired_format = audio_client
        .is_supported_exclusive_with_quirks(&desired_format)
        .unwrap();

    // Blockalign is the number of bytes per frame
    let blockalign = desired_format.get_blockalign();
    debug!("Desired playback format: {:?}", desired_format);

    let (def_period, min_period) = audio_client.get_device_period().unwrap();

    // Set some period as an example, using 128 byte alignment to satisfy for example Intel HDA devices.
    let desired_period = audio_client
        .calculate_aligned_period_near(3 * min_period / 2, Some(128), &desired_format)
        .unwrap();

    debug!(
        "periods in 100ns units {}, minimum {}, wanted {}",
        def_period, min_period, desired_period
    );

    let mode = StreamMode::EventsExclusive {
        period_hns: desired_period,
    };
    // A device that wants another buffer size answers with AUDCLNT_E_BUFFER_SIZE_NOT_ALIGNED.
    // In event driven mode initialize_client retries with an aligned size by itself,
    // so the buffer can end up larger than asked for.
    let init_result =
        audio_client.initialize_client(&desired_format, Direction::Render, mode, None);
    match init_result {
        Ok(()) => debug!(
            "IAudioClient::Initialize ok, buffer size {} frames",
            audio_client.get_buffer_size().unwrap()
        ),
        Err(e) => {
            if let WasapiError::Windows(werr) = e {
                // Some of the possible errors. See the documentation for the full list and descriptions.
                // https://docs.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-initialize
                match werr.code() {
                    E_INVALIDARG => {
                        error!("IAudioClient::Initialize: Invalid argument");
                        panic!("IAudioClient::Initialize failed");
                    }
                    AUDCLNT_E_DEVICE_IN_USE => {
                        error!("IAudioClient::Initialize: The device is already in use");
                        panic!("IAudioClient::Initialize failed");
                    }
                    AUDCLNT_E_UNSUPPORTED_FORMAT => {
                        error!(
                            "IAudioClient::Initialize The device does not support the audio format"
                        );
                        panic!("IAudioClient::Initialize failed");
                    }
                    AUDCLNT_E_EXCLUSIVE_MODE_NOT_ALLOWED => {
                        error!("IAudioClient::Initialize: Exclusive mode is not allowed");
                        panic!("IAudioClient::Initialize failed");
                    }
                    AUDCLNT_E_ENDPOINT_CREATE_FAILED => {
                        error!("IAudioClient::Initialize: Failed to create endpoint");
                        panic!("IAudioClient::Initialize failed");
                    }
                    _ => {
                        error!(
                            "IAudioClient::Initialize: Other error, HRESULT: {:#010x}, info: {:?}",
                            werr.code().0,
                            werr.message()
                        );
                        panic!("IAudioClient::Initialize failed");
                    }
                };
            } else {
                panic!("IAudioClient::Initialize: Other error {:?}", e);
            }
        }
    };

    let mut rng = rand::rng();

    let h_event = audio_client.set_get_eventhandle().unwrap();

    let render_client = audio_client.get_audiorenderclient().unwrap();

    let mut write_frames = |nbr_frames: usize| {
        let mut data = vec![0u8; nbr_frames * blockalign as usize];
        for frame in data.chunks_exact_mut(blockalign as usize) {
            let sample: u32 = rng.random();
            let sample_bytes = sample.to_le_bytes();
            for value in frame.chunks_exact_mut(blockalign as usize / channels) {
                for (bufbyte, samplebyte) in value.iter_mut().zip(sample_bytes.iter()) {
                    *bufbyte = *samplebyte;
                }
            }
        }
        trace!("write {} frames", nbr_frames);
        render_client.write_to_device(&data, None).unwrap();
        trace!("write ok");
    };

    // Fill the buffer before starting the stream, so that playback starts with
    // real audio instead of an empty buffer.
    // https://learn.microsoft.com/en-us/windows/win32/coreaudio/rendering-a-stream
    let buffer_frame_count = audio_client.get_available_space_in_frames().unwrap();
    write_frames(buffer_frame_count as usize);

    audio_client.start_stream().unwrap();
    loop {
        if h_event.wait_for_event(1000).is_err() {
            error!("error, stopping playback");
            audio_client.stop_stream().unwrap();
            break;
        }
        let buffer_frame_count = audio_client.get_available_space_in_frames().unwrap();
        write_frames(buffer_frame_count as usize);
    }
}
