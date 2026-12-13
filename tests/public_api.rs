// Integration tests that need no audio device.
//
// These run in the normal CI job, on a runner that has no audio endpoint at all.
// That is coverage no other test can give: the behaviour of the enumerator when
// there is nothing to enumerate is asserted here, guarded by WASAPI_EXPECT_NO_DEVICES
// so the same test is harmless on a machine that does have devices.
//
// Being outside the crate, these also use the public surface the way a downstream
// crate does. `WasapiRes` is crate private, so everything here spells out
// `Result<_, WasapiError>`.
//
// What is tested is the crate's own arithmetic: channel masks, periods, and the two
// bit mask wrappers. Nothing here calls into Windows except the enumerator test.

use wasapi::*;

/// Whether the runner is expected to have no audio devices at all.
fn expect_no_devices() -> bool {
    std::env::var_os("WASAPI_EXPECT_NO_DEVICES").is_some()
}

/// The enumerator works on a machine with no audio device.
///
/// Creating it and listing an empty collection has to succeed, while asking for a
/// default device has to fail rather than panic. Only asserted when the
/// environment says there really are no devices, which is the CI job that runs on
/// a bare Windows runner.
#[test]
fn enumerator_works_without_any_device() {
    windows_core::init_mta().unwrap();
    let enumerator = DeviceEnumerator::new().expect("DeviceEnumerator::new failed");

    for direction in [Direction::Render, Direction::Capture] {
        let collection = enumerator
            .get_device_collection(direction)
            .expect("get_device_collection failed");
        let count = collection
            .get_nbr_devices()
            .expect("get_nbr_devices failed");
        let default = enumerator.get_default_device(direction);
        match &default {
            Ok(device) => println!(
                "{direction}: {count} devices, default: {}",
                device.get_friendlyname().unwrap_or_default()
            ),
            Err(e) => println!("{direction}: {count} devices, no default device: {e}"),
        }

        if expect_no_devices() {
            assert_eq!(count, 0, "{direction} devices on a runner with none");
            assert!(
                default.is_err(),
                "a default {direction} device appeared on a runner with none"
            );
            // An empty collection still iterates, it just yields nothing.
            assert_eq!((&collection).into_iter().len(), 0);
            assert_eq!((&collection).into_iter().count(), 0);
            assert!(collection.get_device_at_index(0).is_err());
        }
    }
}

/// A channel mask for an n channel layout has exactly n positions in it.
///
/// The doctest on `make_channelmasks` covers three channels. This covers the rest,
/// including the two counts where the list collapses.
#[test]
fn channel_masks_are_consistent() {
    for channels in 1..=18 {
        let masks = make_channelmasks(channels);
        assert_eq!(
            masks.last(),
            Some(&0),
            "the {channels} channel list does not end with the zero mask: {masks:x?}"
        );
        for mask in &masks[..masks.len() - 1] {
            assert_ne!(
                *mask, 0,
                "a zero mask before the end for {channels} channels"
            );
            assert_eq!(
                mask.count_ones() as usize,
                channels,
                "mask {mask:#x} for {channels} channels has {} positions",
                mask.count_ones()
            );
        }
        assert_eq!(make_simple_channelmask(channels), (1 << channels) - 1);
    }

    // Above the 18 defined positions there is nothing left to assign, so the only
    // option is the zero mask.
    for channels in 19..=32 {
        assert_eq!(make_channelmasks(channels), vec![0]);
        assert_eq!(make_simple_channelmask(channels), 0);
    }
}

/// A period converted from frames and back gives the frames again.
#[test]
fn period_arithmetic_round_trips() {
    for rate in [44100, 48000, 88200, 96000, 192000] {
        let mut previous = 0;
        for frames in [1, 16, 128, 441, 480, 1024, 4096, 44100] {
            let period = calculate_period_100ns(frames, rate);
            assert!(period > previous, "{period} is not above {previous}");
            previous = period;

            // 100 ns units, so a period of p covers p * rate / 10_000_000 frames.
            let back = (period as f64 * rate as f64 / 10_000_000.0).round() as i64;
            assert!(
                (back - frames).abs() <= 1,
                "{frames} frames at {rate} Hz became {period} units and back to {back}"
            );
        }
    }
}

/// The three buffer flags survive a round trip through the raw bit mask.
#[test]
fn buffer_flags_round_trip() {
    let none = BufferFlags::none();
    assert!(!none.data_discontinuity && !none.silent && !none.timestamp_error);
    assert_eq!(none.to_u32(), 0);
    assert_eq!(BufferFlags::default(), none);
    assert_eq!(BufferInfo::default(), BufferInfo::none());

    // AUDCLNT_BUFFERFLAGS_DATA_DISCONTINUITY, _SILENT and _TIMESTAMP_ERROR are
    // bits 0, 1 and 2, and each one is read out on its own.
    let discontinuity = BufferFlags::new(0x1);
    assert!(discontinuity.data_discontinuity && !discontinuity.silent);
    let silent = BufferFlags::new(0x2);
    assert!(silent.silent && !silent.data_discontinuity && !silent.timestamp_error);
    let timestamp = BufferFlags::new(0x4);
    assert!(timestamp.timestamp_error && !timestamp.silent);

    // Every combination of the three survives the round trip.
    for mask in 0..8u32 {
        let flags = BufferFlags::new(mask);
        assert_eq!(
            flags.to_u32(),
            mask,
            "{mask:#x} came back as {:#x}",
            flags.to_u32()
        );
    }

    // A bit the crate does not model is dropped rather than carried through.
    assert_eq!(BufferFlags::new(0x8).to_u32(), 0);
}

/// The hardware support bits are read out independently of each other.
#[test]
fn hardware_support_bits() {
    let none = HardwareSupport::new(0);
    assert!(!none.volume && !none.mute && !none.meter);

    // ENDPOINT_HARDWARE_SUPPORT_VOLUME, _MUTE and _METER are bits 0, 1 and 2.
    let volume = HardwareSupport::new(0x1);
    assert!(volume.volume && !volume.mute && !volume.meter);
    let mute = HardwareSupport::new(0x2);
    assert!(!mute.volume && mute.mute && !mute.meter);
    let meter = HardwareSupport::new(0x4);
    assert!(!meter.volume && !meter.mute && meter.meter);

    let all = HardwareSupport::new(0x7);
    assert!(all.volume && all.mute && all.meter);
}

/// The plain enums display as their variant names, the same as their Debug output.
#[test]
#[allow(deprecated)]
fn enums_display_as_variant_names() {
    fn check<T: std::fmt::Display + std::fmt::Debug>(values: &[T]) {
        for value in values {
            assert_eq!(format!("{value}"), format!("{value:?}"));
        }
    }
    check(&[TimingMode::Polling, TimingMode::Events]);
    check(&[
        DisconnectReason::DeviceRemoval,
        DisconnectReason::ServerShutdown,
        DisconnectReason::FormatChanged,
        DisconnectReason::SessionLogoff,
        DisconnectReason::SessionDisconnected,
        DisconnectReason::ExclusiveModeOverride,
        DisconnectReason::Unknown,
    ]);
    check(&[
        StreamCategory::Other,
        StreamCategory::ForegroundOnlyMedia,
        StreamCategory::Communications,
        StreamCategory::Alerts,
        StreamCategory::SoundEffects,
        StreamCategory::GameEffects,
        StreamCategory::GameMedia,
        StreamCategory::GameChat,
        StreamCategory::Speech,
        StreamCategory::Movie,
        StreamCategory::Media,
        StreamCategory::FarFieldSpeech,
        StreamCategory::UniformSpeech,
        StreamCategory::VoiceTyping,
    ]);
    check(&[
        StreamOption::Raw,
        StreamOption::MatchFormat,
        StreamOption::Ambisonics,
    ]);
}

/// A wave format displays as a short summary of its fields.
#[test]
fn waveformat_display() {
    let padded = WaveFormat::new(32, 24, SampleType::Int, 48000, 2, None);
    assert_eq!(
        padded.to_string(),
        "Int 24/32 bit, 2 channels, 48000 Hz, mask 0x3"
    );
    let float = WaveFormat::new(32, 32, SampleType::Float, 44100, 6, Some(0x3f));
    assert_eq!(
        float.to_string(),
        "Float 32/32 bit, 6 channels, 44100 Hz, mask 0x3f"
    );
}

/// The Debug output of the callback holders says which callbacks are set.
#[test]
fn callbacks_debug_shows_what_is_set() {
    let mut callbacks = EventCallbacks::new();
    assert!(format!("{callbacks:?}").contains("disconnected: false"));
    callbacks.set_disconnected_callback(|_| {});
    let debug = format!("{callbacks:?}");
    assert!(debug.contains("disconnected: true"), "{debug}");
    assert!(debug.contains("state: false"), "{debug}");

    let mut device_callbacks = DeviceEventCallbacks::new();
    device_callbacks.set_device_added_callback(|_| {});
    let debug = format!("{device_callbacks:?}");
    assert!(debug.contains("device_added: true"), "{debug}");
    assert!(debug.contains("device_removed: false"), "{debug}");
}

/// A stream option accumulates into the properties rather than replacing what is there.
///
/// `set_properties` itself is a one-line call into Windows, but `set_option` ORs its
/// bits together, which is the crate's own arithmetic. The builder exposes no getter,
/// so the Debug output is the only way to see it from outside.
#[test]
fn client_properties_accumulate_options() {
    let raw = AudioClientProperties::new().set_option(StreamOption::Raw);
    let both = AudioClientProperties::new()
        .set_option(StreamOption::Raw)
        .set_option(StreamOption::MatchFormat);
    let twice = AudioClientProperties::new()
        .set_option(StreamOption::Raw)
        .set_option(StreamOption::Raw);

    // A second, different option has to add to the first rather than replace it.
    assert_ne!(
        format!("{raw:?}"),
        format!("{both:?}"),
        "a second option did not change the properties"
    );
    // The same option twice is still just that option, since the bits are ORed.
    assert_eq!(
        format!("{raw:?}"),
        format!("{twice:?}"),
        "setting the same option twice changed the result"
    );
}

/// A null raw pointer is refused with `E_POINTER` rather than dereferenced.
///
/// The check is the crate's own and happens before anything reaches Windows,
/// so it needs no device and no COM.
#[test]
fn null_raw_pointers_are_refused() {
    let is_e_pointer =
        |error: &WasapiError| matches!(error, WasapiError::Windows(e) if e.code() == E_POINTER);

    let device = unsafe { Device::from_raw(std::ptr::null_mut()) };
    assert!(
        matches!(&device, Err(e) if is_e_pointer(e)),
        "Device::from_raw(null) did not give E_POINTER"
    );

    let client = unsafe { AudioClient::from_raw(std::ptr::null_mut(), Direction::Render) };
    assert!(
        matches!(&client, Err(e) if is_e_pointer(e)),
        "AudioClient::from_raw(null) did not give E_POINTER"
    );
}

/// The exported subformat constants are the ones the crate maps to sample types.
///
/// A caller compares a raw subformat against these, so they have to agree with
/// what [DataRange::sample_type] does with the same GUID.
#[test]
fn subformat_constants_match_sample_types() {
    let range = |subformat| DataRange {
        max_channels: 2,
        min_bits_per_sample: 16,
        max_bits_per_sample: 32,
        min_samplerate: 44100,
        max_samplerate: 48000,
        subformat,
    };
    assert_eq!(
        range(KSDATAFORMAT_SUBTYPE_PCM).sample_type(),
        Some(SampleType::Int)
    );
    assert_eq!(
        range(KSDATAFORMAT_SUBTYPE_IEEE_FLOAT).sample_type(),
        Some(SampleType::Float)
    );
    assert_eq!(range(GUID::zeroed()).sample_type(), None);
}

/// A format read back through its own raw pointer is the same format.
///
/// Covers both layouts behind the pointer: the extensible one from [WaveFormat::new],
/// and the plain `WAVEFORMATEX` one from [WaveFormat::to_waveformatex].
#[test]
fn wave_format_round_trips_through_raw() {
    let extensible = WaveFormat::new(24, 20, SampleType::Int, 96000, 6, Some(0x3f));
    let plain = WaveFormat::new(16, 16, SampleType::Int, 44100, 2, None)
        .to_waveformatex()
        .unwrap();
    for format in [extensible, plain] {
        let again = unsafe { WaveFormat::parse(format.as_raw()) }.unwrap();
        assert_eq!(again.get_bitspersample(), format.get_bitspersample());
        assert_eq!(
            again.get_validbitspersample(),
            format.get_validbitspersample()
        );
        assert_eq!(again.get_samplespersec(), format.get_samplespersec());
        assert_eq!(again.get_nchannels(), format.get_nchannels());
        assert_eq!(again.get_dwchannelmask(), format.get_dwchannelmask());
        assert_eq!(
            again.get_subformat().unwrap(),
            format.get_subformat().unwrap()
        );
    }
}

/// The wrappers of agile objects can be sent to and shared with other threads.
///
/// A compile time check, it fails to build rather than at run time.
/// That the objects really are agile is checked in `tests/device/agility.rs`.
#[test]
fn agile_wrappers_are_send_and_sync() {
    fn send_and_sync<T: Send + Sync>() {}
    send_and_sync::<DeviceEnumerator>();
    send_and_sync::<DeviceEventRegistration>();
    send_and_sync::<AudioClient>();
    send_and_sync::<AudioRenderClient>();
    send_and_sync::<AudioCaptureClient>();
    send_and_sync::<AudioClock>();
    send_and_sync::<AudioSessionManager>();
    send_and_sync::<AudioSessionEnumerator>();
    send_and_sync::<AudioSessionControl>();
    send_and_sync::<EventRegistration>();
    send_and_sync::<AudioMeterInformation>();
    send_and_sync::<AudioEffectsManager>();
    send_and_sync::<AcousticEchoCancellationControl>();
    send_and_sync::<Handle>();
}

/// A pending activation can be awaited on any thread.
/// It holds no COM object, so this follows from its fields alone.
#[test]
fn pending_activation_is_send_and_sync() {
    fn send_and_sync<T: Send + Sync>() {}
    send_and_sync::<PendingActivation>();
}

/// A device interface path with a nul in it is rejected before anything reaches Windows,
/// rather than being passed on cut short at the nul.
#[test]
fn device_interface_path_with_nul_is_rejected() {
    let path = "\\\\?\\SWD#MMDEVAPI#\0{0.0.0.00000000}";
    let error = AudioClient::from_device_path(path, Direction::Render)
        .join()
        .expect_err("a path with a nul was accepted");
    assert!(
        matches!(&error, WasapiError::Windows(e) if e.code() == E_INVALIDARG),
        "expected E_INVALIDARG, got {error}"
    );
}

/// An error from starting an activation comes out of the first poll.
#[test]
fn pending_activation_start_error_is_awaited() {
    let pending = AudioClient::from_device_path("\0", Direction::Render);
    let error = pollster::block_on(pending).expect_err("a path with a nul was accepted");
    assert!(
        matches!(&error, WasapiError::Windows(e) if e.code() == E_INVALIDARG),
        "expected E_INVALIDARG, got {error}"
    );
}
