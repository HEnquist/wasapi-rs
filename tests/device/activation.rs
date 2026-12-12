// Clients activated through `ActivateAudioInterfaceAsync` rather than an `IMMDevice`.
//
// The tests at the end cover `AudioClient::new_default_device_client`, which activates
// the default device with automatic stream routing. They run on whatever the default
// devices are, which is not necessarily the cable, but they still take the fixture so
// that they are serialised with the rest of the suite.
//
// The `pending_activation` tests cover `PendingActivation`, which all the blocking
// constructors are built on: awaiting it, and dropping it before it is done.
// The `device_path_meter` and `device_path_session_manager` tests cover the other
// interfaces that a device interface path can be activated as.
//
// The rest covers the two ways in for a device found by some other means than the
// `DeviceCollection`, for instance through the WinRT `MediaDevice` and
// `DeviceInformation` classes: `AudioClient::from_device_path`, which takes
// the device interface path and activates it, and `AudioClient::from_raw`,
// which wraps an interface the caller activated with bindings of its own.
//
// There is no WinRT here. What those classes hand over is a device interface path for
// `ActivateAudioInterfaceAsync`, and that path is built from the same endpoint id an
// `IMMDevice` reports, so `interface_path` below produces what `DeviceInformation.Id`
// would have given and the test takes the same route without pulling the WinRT
// projections into the suite. The completion handler is a copy of the private one in
// the library, which is the point: it is what a caller of `from_raw` has to write.

use crate::bindings::{
    ActivateAudioInterfaceAsync, DEVINTERFACE_AUDIO_CAPTURE, DEVINTERFACE_AUDIO_RENDER,
    ERROR_FILE_NOT_FOUND, FACILITY_WIN32, IActivateAudioInterfaceAsyncOperation,
    IActivateAudioInterfaceCompletionHandler, IActivateAudioInterfaceCompletionHandler_Impl,
    IAudioClient, S_OK,
};
use crate::support;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Condvar, Mutex};
use std::task::{Context, Poll, Wake, Waker};
use std::time::{Duration, Instant};
use wasapi::*;
use windows_core::{Interface, PCWSTR, Ref, implement};

/// `HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)`, which windows-core has no function for.
const FILE_NOT_FOUND: HRESULT =
    HRESULT::from_components(1, FACILITY_WIN32 as u32, ERROR_FILE_NOT_FOUND as u32);

/// Signals the waiting thread when the activation has finished.
#[implement(IActivateAudioInterfaceCompletionHandler)]
struct Handler(Arc<(Mutex<bool>, Condvar)>);

impl IActivateAudioInterfaceCompletionHandler_Impl for Handler_Impl {
    fn ActivateCompleted(&self, _operation: Ref<IActivateAudioInterfaceAsyncOperation>) -> HRESULT {
        let (lock, cvar) = &*self.0;
        *lock.lock().unwrap() = true;
        cvar.notify_one();
        S_OK
    }
}

/// The device interface path for an endpoint id, in the form WinRT reports.
///
/// `ActivateAudioInterfaceAsync` does not take the bare endpoint id that
/// `Device::get_id` returns, it takes the software device path that wraps it, and
/// passing the id alone fails with `ERROR_FILE_NOT_FOUND`. The path is the MMDEVAPI
/// software enumerator, the endpoint id, and the interface class of the direction.
fn interface_path(id: &str, direction: Direction) -> String {
    let class = match direction {
        Direction::Render => DEVINTERFACE_AUDIO_RENDER,
        Direction::Capture => DEVINTERFACE_AUDIO_CAPTURE,
    };
    // The Debug impl of GUID is the canonical hyphenated form, not a derived one,
    // and the doubled braces are the literal pair the path needs around it.
    format!("\\\\?\\SWD#MMDEVAPI#{id}#{{{class:?}}}")
}

/// Activate an `IAudioClient` on the endpoint with the given id, the long way round.
///
/// Blocks until the activation completes. No timeout: the callback is made by the
/// audio service, and if that never answers the test harness hanging is a clearer
/// signal than a spurious failure would be.
fn activate(id: &str, direction: Direction) -> windows_core::Result<IAudioClient> {
    let path = interface_path(id, direction);
    println!("activating {path}");
    let path: Vec<u16> = path.encode_utf16().chain(std::iter::once(0)).collect();
    let setup = Arc::new((Mutex::new(false), Condvar::new()));
    let callback: IActivateAudioInterfaceCompletionHandler = Handler(setup.clone()).into();

    let operation = unsafe {
        ActivateAudioInterfaceAsync(PCWSTR(path.as_ptr()), &IAudioClient::IID, None, &callback)?
    };

    let (lock, cvar) = &*setup;
    let mut completed = lock.lock().unwrap();
    while !*completed {
        completed = cvar.wait(completed).unwrap();
    }
    drop(completed);

    let mut client = None;
    let mut result = HRESULT::default();
    unsafe { operation.GetActivateResult(&mut result, &mut client).ok()? };
    result.ok()?;
    // Safe to unwrap once the result above is checked.
    client.unwrap().cast()
}

/// A wrapped client streams like one from `Device::get_iaudioclient`.
///
/// Renders a short run of silence on the cable and asserts the rate, which is what
/// `streams::render_mechanics` does to a client obtained the normal way. Only shared
/// mode is covered here: what is under test is the constructor, and the sharing and
/// timing modes are already covered in full by `streams`.
#[test]
fn activated_client_renders() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    let id = fixture.cable.render.get_id().unwrap();
    let interface = activate(&id, Direction::Render).expect("ActivateAudioInterfaceAsync failed");

    // The endpoint is a render endpoint, so that is what the direction describes,
    // and the stream direction passed to initialize_client is Render as well.
    // The wrapper takes a reference of its own, so the interface can go right away.
    let mut client = unsafe { AudioClient::from_raw(interface.as_raw(), Direction::Render) }
        .expect("AudioClient::from_raw failed");
    drop(interface);
    let format = client.get_mixformat().unwrap();
    let (def_period, _min_period) = client.get_device_period().unwrap();
    let mode = support::mode_for(
        &client,
        ShareMode::Shared,
        TimingMode::Events,
        def_period,
        &format,
    )
    .unwrap();
    client
        .initialize_client(&format, Direction::Render, mode, None)
        .unwrap();

    let run = support::render_for(&client, &format, support::RUN_TIME).unwrap();
    support::assert_rate(&run, &format, "activated render");
}

/// The accessors report what the constructor was told, before and after initialising.
#[test]
fn activated_client_reports_its_state() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    let id = fixture.cable.capture.get_id().unwrap();
    let interface = activate(&id, Direction::Capture).expect("ActivateAudioInterfaceAsync failed");

    let mut client = unsafe { AudioClient::from_raw(interface.as_raw(), Direction::Capture) }
        .expect("AudioClient::from_raw failed");
    assert_eq!(client.get_direction(), Direction::Capture);
    assert_eq!(client.get_sharemode(), None);
    assert_eq!(client.get_timing_mode(), None);

    let format = client.get_mixformat().unwrap();
    let (def_period, _min_period) = client.get_device_period().unwrap();
    let mode = support::mode_for(
        &client,
        ShareMode::Shared,
        TimingMode::Polling,
        def_period,
        &format,
    )
    .unwrap();
    client
        .initialize_client(&format, Direction::Capture, mode, None)
        .unwrap();

    assert_eq!(client.get_direction(), Direction::Capture);
    assert_eq!(client.get_sharemode(), Some(ShareMode::Shared));
    assert_eq!(client.get_timing_mode(), Some(TimingMode::Polling));
}

/// A client from a device interface path reports the direction it was given,
/// and streams in shared mode in both directions.
#[test]
fn device_path_client_streams() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    for (device, direction) in [
        (&fixture.cable.render, Direction::Render),
        (&fixture.cable.capture, Direction::Capture),
    ] {
        let path = interface_path(&device.get_id().unwrap(), direction);
        println!("activating {path}");
        let mut client =
            AudioClient::from_device_path(&path, direction).expect("from_device_path failed");
        assert_eq!(client.get_direction(), direction);
        assert_eq!(client.get_sharemode(), None);
        assert_eq!(client.get_timing_mode(), None);

        let format = client.get_mixformat().unwrap();
        let (def_period, _min_period) = client.get_device_period().unwrap();
        let mode = support::mode_for(
            &client,
            ShareMode::Shared,
            TimingMode::Events,
            def_period,
            &format,
        )
        .unwrap();
        client
            .initialize_client(&format, direction, mode, None)
            .unwrap();

        let what = format!("device interface {direction:?}");
        let run = match direction {
            Direction::Render => support::render_for(&client, &format, support::RUN_TIME),
            Direction::Capture => support::capture_for(&client, &format, support::RUN_TIME),
        }
        .unwrap();
        support::assert_rate(&run, &format, &what);
    }
}

/// Exclusive mode works on a client from a device interface path, as the documentation
/// of `from_device_path` says, unlike on an auto-routed one.
///
/// Only event driven timing on the render side: the claim is about the activation
/// route, and the timing modes are covered in full by `streams`.
#[test]
fn device_path_client_allows_exclusive() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    let path = interface_path(&fixture.cable.render.get_id().unwrap(), Direction::Render);
    let mut client = AudioClient::from_device_path(&path, Direction::Render).unwrap();
    let wanted = WaveFormat::new(16, 16, SampleType::Int, 48000, 2, None);
    let format = match client.is_supported_exclusive_with_quirks(&wanted) {
        Ok(format) => format,
        Err(e) => {
            support::skip(&format!("the cable takes no exclusive format: {e}"));
            return;
        }
    };
    let (def_period, _min_period) = client.get_device_period().unwrap();
    let mode = support::mode_for(
        &client,
        ShareMode::Exclusive,
        TimingMode::Events,
        def_period,
        &format,
    )
    .unwrap();
    client
        .initialize_client(&format, Direction::Render, mode, None)
        .expect("exclusive mode failed on a device path client");
    assert_eq!(client.get_sharemode(), Some(ShareMode::Exclusive));

    let run = support::render_for(&client, &format, support::RUN_TIME).unwrap();
    support::assert_rate(&run, &format, "device interface exclusive render");
}

/// The bare endpoint id is not a device interface path, and activating it fails with
/// `ERROR_FILE_NOT_FOUND` as the documentation says.
#[test]
fn device_path_client_rejects_bare_endpoint_id() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    let id = fixture.cable.render.get_id().unwrap();
    let error = AudioClient::from_device_path(&id, Direction::Render)
        .expect_err("the bare endpoint id was accepted as a path");
    assert!(
        support::is_hresult(&error, FILE_NOT_FOUND),
        "gave {error}, expected ERROR_FILE_NOT_FOUND"
    );
}

/// How long [block_on] waits for a wake-up before it fails the test.
const WAKE_TIMEOUT: Duration = Duration::from_secs(5);

/// Poll a future to completion on this thread, parking in between.
///
/// The waker unparks the thread. A future that returns `Pending` and is then never
/// woken fails the test instead of hanging it.
fn block_on<F: Future>(future: F) -> F::Output {
    struct Unpark {
        thread: std::thread::Thread,
        woken: AtomicBool,
    }
    impl Wake for Unpark {
        fn wake(self: Arc<Self>) {
            self.wake_by_ref();
        }
        fn wake_by_ref(self: &Arc<Self>) {
            self.woken.store(true, Ordering::SeqCst);
            self.thread.unpark();
        }
    }
    let unpark = Arc::new(Unpark {
        thread: std::thread::current(),
        woken: AtomicBool::new(false),
    });
    let waker = Waker::from(unpark.clone());
    let mut cx = Context::from_waker(&waker);
    let mut future = std::pin::pin!(future);
    // Printed, so the log shows whether the wake-up path was taken at all.
    let mut polls = 0;
    loop {
        polls += 1;
        if let Poll::Ready(output) = future.as_mut().poll(&mut cx) {
            println!("ready after {polls} polls");
            return output;
        }
        let deadline = Instant::now() + WAKE_TIMEOUT;
        while !unpark.woken.swap(false, Ordering::SeqCst) {
            let left = deadline.saturating_duration_since(Instant::now());
            assert!(
                !left.is_zero(),
                "the future returned Pending and was never woken"
            );
            std::thread::park_timeout(left);
        }
    }
}

/// A pending activation completes when awaited, wakes the task that polled it,
/// and gives a client with the state the constructor was told.
#[test]
fn pending_activation_awaits() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    let path = interface_path(&fixture.cable.capture.get_id().unwrap(), Direction::Capture);
    let pending = AudioClient::from_device_path_nonblocking(&path, Direction::Capture)
        .expect("starting the activation failed");
    let client = block_on(pending).expect("the activation failed");
    assert_eq!(client.get_direction(), Direction::Capture);
    assert_eq!(client.get_sharemode(), None);
    assert_eq!(client.get_timing_mode(), None);
    client.get_mixformat().expect("the client does not answer");
}

/// A pending activation that is dropped before it is done does no harm.
///
/// The completion handler still runs after the drop, and owns what the activation needs.
/// The sleep gives it time to run before the next activation on the same endpoint.
#[test]
fn pending_activation_can_be_dropped() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    let path = interface_path(&fixture.cable.render.get_id().unwrap(), Direction::Render);
    for _ in 0..10 {
        drop(AudioClient::from_device_path_nonblocking(&path, Direction::Render).unwrap());
    }
    drop(AudioClient::new_default_device_client_nonblocking(Direction::Render).unwrap());
    drop(
        AudioClient::new_application_loopback_client_nonblocking(std::process::id(), false)
            .unwrap(),
    );
    drop(AudioMeterInformation::from_device_path_nonblocking(&path).unwrap());
    drop(AudioSessionManager::from_device_path_nonblocking(&path).unwrap());
    std::thread::sleep(Duration::from_millis(200));
    let client = AudioClient::from_device_path(&path, Direction::Render)
        .expect("activation failed after dropped ones");
    client.get_mixformat().expect("the client does not answer");
}

/// A meter from a device interface path meters the same channels as one from the device.
#[test]
fn device_path_meter() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    for (device, direction) in [
        (&fixture.cable.render, Direction::Render),
        (&fixture.cable.capture, Direction::Capture),
    ] {
        let path = interface_path(&device.get_id().unwrap(), direction);
        let meter = AudioMeterInformation::from_device_path(&path).expect("meter from path failed");
        let from_device = device.get_audiometerinformation().unwrap();
        assert_eq!(
            meter.get_metering_channel_count().unwrap(),
            from_device.get_metering_channel_count().unwrap(),
            "{direction:?}"
        );
        meter.get_peak_value().expect("the meter does not answer");
    }
}

/// A session manager from a device interface path enumerates sessions.
#[test]
fn device_path_session_manager() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    for (device, direction) in [
        (&fixture.cable.render, Direction::Render),
        (&fixture.cable.capture, Direction::Capture),
    ] {
        let path = interface_path(&device.get_id().unwrap(), direction);
        let manager =
            AudioSessionManager::from_device_path(&path).expect("session manager from path failed");
        let sessions = manager
            .get_audiosessionenumerator()
            .expect("no session enumerator");
        sessions
            .get_count()
            .expect("the enumerator does not answer");
    }
}

/// The default device of a direction, or `None` after a skip note when there is none.
fn default_device(fixture: &support::Fixture, direction: Direction) -> Option<Device> {
    match fixture.enumerator.get_default_device(direction) {
        Ok(device) => {
            println!("default {}", support::describe(&device));
            Some(device)
        }
        Err(e) => {
            support::skip(&format!("no default {direction:?} device: {e}"));
            None
        }
    }
}

/// An auto-routed client activates, reports the direction it was given, and streams
/// in shared mode in both directions.
#[test]
fn default_device_client_streams() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    for direction in [Direction::Render, Direction::Capture] {
        if default_device(&fixture, direction).is_none() {
            continue;
        }
        let mut client = AudioClient::new_default_device_client(direction)
            .expect("new_default_device_client failed");
        assert_eq!(client.get_direction(), direction);
        assert_eq!(client.get_sharemode(), None);
        assert_eq!(client.get_timing_mode(), None);

        let format = client.get_mixformat().unwrap();
        let (def_period, _min_period) = client.get_device_period().unwrap();
        let mode = support::mode_for(
            &client,
            ShareMode::Shared,
            TimingMode::Events,
            def_period,
            &format,
        )
        .unwrap();
        client
            .initialize_client(&format, direction, mode, None)
            .unwrap();

        let what = format!("auto-routed {direction:?}");
        let run = match direction {
            Direction::Render => support::render_for(&client, &format, support::RUN_TIME),
            Direction::Capture => support::capture_for(&client, &format, support::RUN_TIME),
        }
        .unwrap();
        support::assert_rate(&run, &format, &what);
    }
}

/// Exclusive mode fails as the documentation of `new_default_device_client` says.
///
/// The format queries agree with those on the device itself, and then `Initialize`
/// fails with `E_INVALIDARG`. This is Windows behaviour, not the wrapper's, and the
/// test is here to notice if the documented claim goes stale.
#[test]
fn default_device_client_rejects_exclusive() {
    let Some(fixture) = support::fixture() else {
        return;
    };
    for direction in [Direction::Render, Direction::Capture] {
        let Some(device) = default_device(&fixture, direction) else {
            continue;
        };
        let device_format = device.get_device_format().unwrap();
        let on_device = device
            .get_iaudioclient()
            .unwrap()
            .is_supported_exclusive_with_quirks(&device_format);
        let mut client = AudioClient::new_default_device_client(direction).unwrap();
        let auto_routed = client.is_supported_exclusive_with_quirks(&device_format);
        assert_eq!(
            auto_routed.is_ok(),
            on_device.is_ok(),
            "{direction:?}: the device gave {on_device:?}, the auto-routed client {auto_routed:?}"
        );
        let Ok(format) = auto_routed else {
            println!("{direction:?}: the device takes no exclusive format, nothing more to check");
            continue;
        };

        for timing in [TimingMode::Events, TimingMode::Polling] {
            let (def_period, _min_period) = client.get_device_period().unwrap();
            let mode =
                support::mode_for(&client, ShareMode::Exclusive, timing, def_period, &format)
                    .unwrap();
            let error = client
                .initialize_client(&format, direction, mode, None)
                .expect_err("exclusive mode initialised on an auto-routed client");
            assert!(
                support::is_hresult(&error, E_INVALIDARG),
                "{direction:?} {timing:?}: gave {error}, expected E_INVALIDARG"
            );
            // A failed Initialize leaves the client invalidated, so take a fresh one.
            client = AudioClient::new_default_device_client(direction).unwrap();
        }
    }
}
