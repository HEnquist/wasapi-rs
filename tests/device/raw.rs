// The raw COM pointer accessors.
//
// These exist so that a caller can reach what the crate does not wrap, with whatever
// Windows bindings it uses itself. The tests are about the crate's side of that: a
// pointer handed out can be wrapped again, the wrapper holds a reference of its own,
// the interface is looked up rather than assumed, a service the crate does not wrap
// can be activated through the device, a newer interface version can be reached
// from the client, and the event handle works in a wait on several handles at once.
// The caller's side uses the bindings in tests/device/bindings.rs.

use crate::bindings::{
    CLSCTX_ALL, CloseHandle, CreateEventW, HANDLE, IAudioClient, IAudioClient3,
    IAudioEndpointVolume, IMMDevice, SetEvent, WaitForMultipleObjects,
};
use crate::support;
use std::os::windows::io::AsRawHandle;
use wasapi::*;
use windows_core::{Interface, PCWSTR};

/// An endpoint service the crate does not wrap can be activated through the device.
///
/// `IAudioEndpointVolume` is the case the accessor was added for: nothing in the
/// crate reaches it, while `HardwareSupport::volume` reports that the endpoint has
/// it. The volume is only read here, never set, since the tests run against whatever
/// machine happens to host them.
#[test]
fn endpoint_volume_through_as_raw() {
    let Some(fx) = support::fixture() else { return };

    let raw = fx.cable.render.as_raw();
    let device = unsafe { IMMDevice::from_raw_borrowed(&raw) }.expect("as_raw gave a null pointer");
    let volume: IAudioEndpointVolume = unsafe { device.Activate(CLSCTX_ALL as u32, None) }
        .expect("could not activate IAudioEndpointVolume");

    let mut level = 0.0;
    unsafe { volume.GetMasterVolumeLevelScalar(&mut level) }.unwrap();
    let mut muted = Default::default();
    unsafe { volume.GetMute(&mut muted) }.unwrap();
    let muted = muted.as_bool();
    println!("master volume {level:.3}, muted {muted}");
    assert!(
        (0.0..=1.0).contains(&level),
        "scalar volume {level} is outside 0.0 to 1.0"
    );
}

/// A device wrapped from its own raw pointer is the same endpoint, in the same direction.
#[test]
fn device_round_trips_through_raw() {
    let Some(fx) = support::fixture() else { return };

    for device in [&fx.cable.render, &fx.cable.capture] {
        let again = unsafe { Device::from_raw(device.as_raw()) }.unwrap();
        assert_eq!(again.get_id().unwrap(), device.get_id().unwrap());
        assert_eq!(again.get_direction(), device.get_direction());
    }
}

/// A client wrapped from a raw pointer keeps working after the original is dropped.
///
/// That is what taking a reference of its own means: the pointer is only borrowed,
/// so the original [AudioClient] may release its reference as soon as it likes.
#[test]
fn audio_client_holds_its_own_reference() {
    let Some(fx) = support::fixture() else { return };
    let original = fx.cable.render.get_iaudioclient().unwrap();
    let format = original.get_mixformat().unwrap();

    let wrapped = unsafe { AudioClient::from_raw(original.as_raw(), Direction::Render) }.unwrap();
    drop(original);

    assert_eq!(
        wrapped.get_mixformat().unwrap().get_samplespersec(),
        format.get_samplespersec()
    );
    assert_eq!(wrapped.get_direction(), Direction::Render);
    assert_eq!(wrapped.get_sharemode(), None);
}

/// A pointer to an object without the wanted interface gives `E_NOINTERFACE`.
///
/// The interface is looked up with QueryInterface, so handing over the wrong kind of
/// object is reported rather than called through the wrong vtable.
#[test]
fn wrong_interface_is_refused() {
    let Some(fx) = support::fixture() else { return };

    let result = unsafe { AudioClient::from_raw(fx.cable.render.as_raw(), Direction::Render) };
    let Err(error) = result else {
        panic!("an IMMDevice was accepted as an IAudioClient");
    };
    assert!(
        support::is_hresult(&error, E_NOINTERFACE),
        "wrapping a device as a client gave {error}, expected E_NOINTERFACE"
    );
}

/// A newer interface version can be reached from the client and called directly.
///
/// What is under test is the accessor, not the interface. `IAudioClient3` happens to be
/// wrapped by the crate as well, see `audioclient23`, so this calls the raw getter and
/// leaves the comparison alone: an interface the crate does not wrap would look exactly
/// the same from here. The client is deliberately left uninitialised, since the call
/// does not need it and casting is all this asks about.
#[test]
fn engine_period_through_as_raw() {
    let Some(fx) = support::fixture() else { return };
    let client = fx.cable.render.get_iaudioclient().unwrap();
    let format = client.get_mixformat().unwrap();

    let raw = client.as_raw();
    let client3: IAudioClient3 = unsafe { IAudioClient::from_raw_borrowed(&raw) }
        .expect("as_raw gave a null pointer")
        .cast()
        .expect("could not cast to IAudioClient3");

    let mut default = 0;
    let mut fundamental = 0;
    let mut min = 0;
    let mut max = 0;
    unsafe {
        client3.GetSharedModeEnginePeriod(
            format.as_raw().cast(),
            &mut default,
            &mut fundamental,
            &mut min,
            &mut max,
        )
    }
    .ok()
    .expect("GetSharedModeEnginePeriod failed");

    println!(
        "engine period in frames: default {default}, fundamental {fundamental}, min {min}, max {max}"
    );
    assert!(min > 0, "the minimum period is {min} frames");
    assert!(
        min <= default && default <= max,
        "the default is outside the range"
    );
}

/// A client initialised behind the crate's back gives no render or capture client.
///
/// The crate never saw the format, so it has no frame size to do its length checks with.
#[test]
fn initialize_through_as_raw_is_reported() {
    let Some(fx) = support::fixture() else { return };

    for device in [&fx.cable.render, &fx.cable.capture] {
        let client = device.get_iaudioclient().unwrap();
        let format = client.get_mixformat().unwrap();
        let raw = client.as_raw();
        let raw_client =
            unsafe { IAudioClient::from_raw_borrowed(&raw) }.expect("as_raw gave a null pointer");
        // Shared mode is 0, and so are the flags of a polled stream without conversion.
        unsafe { raw_client.Initialize(0, 0, 200_000, 0, format.as_raw().cast(), None) }
            .ok()
            .expect("could not initialise the raw client");

        let error = match device.get_direction() {
            Direction::Render => client.get_audiorenderclient().map(drop),
            Direction::Capture => client.get_audiocaptureclient().map(drop),
        }
        .expect_err("got a client without a frame size");
        assert!(
            matches!(error, WasapiError::ClientNotInit),
            "expected ClientNotInit, got {error}"
        );
    }
}

/// The stream's event handle works in a wait on several handles at once.
///
/// This is what the raw handle is for: a render loop that has to wake on its own
/// shutdown event as well as on the device. The second handle is never signalled, so
/// the wait has to come back with the first one.
#[test]
fn event_handle_in_a_multiple_object_wait() {
    let Some(fx) = support::fixture() else { return };
    let Some(opened) = support::open_or_skip(
        &fx.cable.render,
        Direction::Render,
        ShareMode::Shared,
        TimingMode::Events,
    ) else {
        return;
    };
    let event = opened.client.set_get_eventhandle().unwrap();

    // Stands in for a shutdown event. Manual reset, starts unsignalled.
    let quit = unsafe { CreateEventW(None, true, false, PCWSTR::null()) };
    assert!(!quit.is_null(), "could not create the second event");

    let handles: [HANDLE; 2] = [event.as_raw_handle(), quit];
    let count = handles.len() as u32;
    opened.client.start_stream().unwrap();
    let result = unsafe { WaitForMultipleObjects(count, handles.as_ptr(), false, 2000) };
    opened.client.stop_stream().unwrap();

    // WAIT_OBJECT_0 is the first handle, so the device woke the wait.
    assert_eq!(
        result, 0,
        "the wait returned {result:#x}, expected the audio event at index 0"
    );

    // And the other way round: signalling the second handle on a stopped stream, where
    // the device never fires, has to come back with index 1 rather than time out.
    assert!(
        unsafe { SetEvent(quit) }.as_bool(),
        "could not signal the event"
    );
    let result = unsafe { WaitForMultipleObjects(count, handles.as_ptr(), false, 2000) };
    assert_eq!(
        result, 1,
        "the wait returned {result:#x}, expected the signalled handle at index 1"
    );

    // The crate's Handle closes its own event on drop, this one is the test's to close.
    assert!(
        unsafe { CloseHandle(quit) }.as_bool(),
        "could not close the event"
    );
}
