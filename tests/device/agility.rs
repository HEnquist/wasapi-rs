// The COM objects behind the wrappers that are Send and Sync.
//
// The crate implements Send and Sync for these wrappers because the objects inside
// are agile, which Windows does not document anywhere. These tests check that they
// still are, by the criterion from issue #95: the object implements IAgileObject, or
// it marshals with the free-threaded marshaler. Either one means that it can be
// called from any apartment.
//
// The crate has raw accessors only for the client and the device, so the tests get
// the other objects the way the crate does, through those two pointers.
//
// Left out:
// - AcousticEchoCancellationControl, since the cable has no AEC, see `errors`.
// - DeviceCollection, which is not agile and stays !Send, like Device.
// - The callback objects of EventRegistration and DeviceEventRegistration. They are
//   the crate's own, and windows-core makes `#[implement]` objects agile.

use crate::bindings::{
    CLSCTX_ALL, CoCreateInstance, IAgileObject, IAudioCaptureClient, IAudioClient, IAudioClock,
    IAudioEffectsManager, IAudioMeterInformation, IAudioRenderClient, IAudioSessionControl,
    IAudioSessionManager, IAudioSessionManager2, IMMDevice, IMMDeviceEnumerator, IMarshal,
    MMDeviceEnumerator, MSHCTX_INPROC, MSHLFLAGS_NORMAL,
};
use crate::support;
use wasapi::*;
use windows_core::{GUID, IUnknown, Interface};

/// `CLSID_InProcFreeMarshaler`, which the metadata has no value for.
const FREE_THREADED_MARSHALER: GUID = GUID::from_u128(0x0000033a_0000_0000_c000_000000000046);

/// What makes an object agile.
#[derive(Debug, PartialEq)]
enum Agility {
    /// It implements `IAgileObject`.
    AgileObject,
    /// It marshals with the free-threaded marshaler.
    FreeThreadedMarshaler,
}

/// What makes the object agile, or `None` if nothing does.
fn agility(object: &impl Interface) -> Option<Agility> {
    if object.cast::<IAgileObject>().is_ok() {
        return Some(Agility::AgileObject);
    }
    let marshal: IMarshal = object.cast().ok()?;
    let mut clsid = GUID::zeroed();
    unsafe {
        marshal.GetUnmarshalClass(
            &IUnknown::IID,
            None,
            MSHCTX_INPROC as u32,
            None,
            MSHLFLAGS_NORMAL as u32,
            &mut clsid,
        )
    }
    .ok()
    .ok()?;
    (clsid == FREE_THREADED_MARSHALER).then_some(Agility::FreeThreadedMarshaler)
}

fn assert_agile(name: &str, object: &impl Interface) {
    assert!(
        agility(object).is_some(),
        "{name} is not agile, so its wrapper must not be Send or Sync"
    );
}

fn raw_client(client: &AudioClient) -> IAudioClient {
    let raw = client.as_raw();
    unsafe { IAudioClient::from_raw_borrowed(&raw) }
        .expect("as_raw gave a null pointer")
        .clone()
}

fn raw_device(device: &Device) -> IMMDevice {
    let raw = device.as_raw();
    unsafe { IMMDevice::from_raw_borrowed(&raw) }
        .expect("as_raw gave a null pointer")
        .clone()
}

/// A shared mode client, initialised so that its services can be reached.
fn opened(device: &Device, direction: Direction) -> Option<IAudioClient> {
    let opened = support::open_or_skip(device, direction, ShareMode::Shared, TimingMode::Polling)?;
    Some(raw_client(&opened.client))
}

#[test]
fn audio_client_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let client = fx.cable.render.get_iaudioclient().unwrap();
    assert_agile("IAudioClient", &raw_client(&client));
}

#[test]
fn render_client_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let render = unsafe { client.GetService::<IAudioRenderClient>() }.unwrap();
    assert_agile("IAudioRenderClient", &render);
}

#[test]
fn capture_client_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.capture, Direction::Capture) else {
        return;
    };
    let capture = unsafe { client.GetService::<IAudioCaptureClient>() }.unwrap();
    assert_agile("IAudioCaptureClient", &capture);
}

#[test]
fn audio_clock_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let clock = unsafe { client.GetService::<IAudioClock>() }.unwrap();
    assert_agile("IAudioClock", &clock);
}

#[test]
fn session_control_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let control = unsafe { client.GetService::<IAudioSessionControl>() }.unwrap();
    assert_agile("IAudioSessionControl", &control);
}

#[test]
fn effects_manager_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let manager = unsafe { client.GetService::<IAudioEffectsManager>() }.unwrap();
    assert_agile("IAudioEffectsManager", &manager);
}

#[test]
fn session_manager_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    let manager: IAudioSessionManager =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    assert_agile("IAudioSessionManager", &manager);
}

#[test]
fn session_enumerator_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    let manager: IAudioSessionManager2 =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    let enumerator = unsafe { manager.GetSessionEnumerator() }.unwrap();
    assert_agile("IAudioSessionEnumerator", &enumerator);
}

/// The session controls from the enumerator, as [AudioSessionEnumerator] hands them out.
///
/// The open client makes sure there is at least one session on the endpoint.
#[test]
fn enumerated_session_control_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(_client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let device = raw_device(&fx.cable.render);
    let manager: IAudioSessionManager2 =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    let enumerator = unsafe { manager.GetSessionEnumerator() }.unwrap();
    let mut session = None;
    unsafe { enumerator.GetSession(0, &mut session) }
        .ok()
        .unwrap();
    let session = session.expect("GetSession gave no session");
    assert_agile("IAudioSessionControl from the enumerator", &session);
}

#[test]
fn meter_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    let meter: IAudioMeterInformation =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    assert_agile("IAudioMeterInformation", &meter);
}

/// The device is not agile, which is why [Device] stays `!Send`.
///
/// It is also a negative control.
/// It shows that `agility` can return `None`, so the tests above would catch an object
/// that is not agile.
/// Should it start failing, Windows has made the device agile, and [Device] could be `Send`.
#[test]
fn device_is_not_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    assert_eq!(agility(&device), None, "IMMDevice is agile");
}

#[test]
fn device_enumerator_is_agile() {
    let Some(_fx) = support::fixture() else {
        return;
    };
    let enumerator: IMMDeviceEnumerator =
        unsafe { CoCreateInstance(&MMDeviceEnumerator, None, CLSCTX_ALL as u32) }.unwrap();
    assert_agile("IMMDeviceEnumerator", &enumerator);
}
