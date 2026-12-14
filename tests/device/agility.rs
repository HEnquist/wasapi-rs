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

use crate::activation::interface_path;
use crate::bindings::{
    ActivateAudioInterfaceAsync, CLSCTX_ALL, CoCreateInstance, E_ILLEGAL_METHOD_CALL,
    IActivateAudioInterfaceAsyncOperation, IActivateAudioInterfaceCompletionHandler,
    IActivateAudioInterfaceCompletionHandler_Impl, IAgileObject, IAudioCaptureClient, IAudioClient,
    IAudioClock, IAudioEffectsManager, IAudioMeterInformation, IAudioRenderClient,
    IAudioSessionControl, IAudioSessionManager, IAudioSessionManager2, IMMDevice,
    IMMDeviceEnumerator, IMarshal, MMDeviceEnumerator, MSHCTX_INPROC, MSHLFLAGS_NORMAL, S_OK,
};
use crate::support;
use wasapi::*;
use windows_core::{GUID, IUnknown, Interface, PCWSTR, Ref, implement};

/// `CLSID_InProcFreeMarshaler`, which the metadata has no value for.
const FREE_THREADED_MARSHALER: GUID = GUID::from_u128(0x0000033a_0000_0000_c000_000000000046);

/// What makes an object agile.
#[derive(Debug)]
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
    assert!(agility(&raw_client(&client)).is_some());
}

#[test]
fn render_client_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let render = unsafe { client.GetService::<IAudioRenderClient>() }.unwrap();
    assert!(agility(&render).is_some());
}

#[test]
fn capture_client_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.capture, Direction::Capture) else {
        return;
    };
    let capture = unsafe { client.GetService::<IAudioCaptureClient>() }.unwrap();
    assert!(agility(&capture).is_some());
}

#[test]
fn audio_clock_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let clock = unsafe { client.GetService::<IAudioClock>() }.unwrap();
    assert!(agility(&clock).is_some());
}

#[test]
fn session_control_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let control = unsafe { client.GetService::<IAudioSessionControl>() }.unwrap();
    assert!(agility(&control).is_some());
}

#[test]
fn effects_manager_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let Some(client) = opened(&fx.cable.render, Direction::Render) else {
        return;
    };
    let manager = unsafe { client.GetService::<IAudioEffectsManager>() }.unwrap();
    assert!(agility(&manager).is_some());
}

#[test]
fn session_manager_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    let manager: IAudioSessionManager =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    assert!(agility(&manager).is_some());
}

#[test]
fn session_enumerator_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    let manager: IAudioSessionManager2 =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    let enumerator = unsafe { manager.GetSessionEnumerator() }.unwrap();
    assert!(agility(&enumerator).is_some());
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
    assert!(agility(&session).is_some());
}

#[test]
fn meter_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let device = raw_device(&fx.cable.render);
    let meter: IAudioMeterInformation =
        unsafe { device.Activate(CLSCTX_ALL as u32, None) }.unwrap();
    assert!(agility(&meter).is_some());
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
    assert!(agility(&device).is_none());
}

#[test]
fn device_enumerator_is_agile() {
    let Some(_fx) = support::fixture() else {
        return;
    };
    let enumerator: IMMDeviceEnumerator =
        unsafe { CoCreateInstance(&MMDeviceEnumerator, None, CLSCTX_ALL as u32) }.unwrap();
    assert!(agility(&enumerator).is_some());
}

/// A completion handler that does nothing.
#[implement(IActivateAudioInterfaceCompletionHandler)]
struct IgnoreCompletion;

impl IActivateAudioInterfaceCompletionHandler_Impl for IgnoreCompletion_Impl {
    fn ActivateCompleted(&self, _operation: Ref<IActivateAudioInterfaceAsyncOperation>) -> HRESULT {
        S_OK
    }
}

/// The activation operation, which a [PendingActivation] holds while it waits.
#[test]
fn activation_operation_is_agile() {
    let Some(fx) = support::fixture() else { return };
    let path = interface_path(&fx.cable.render.get_id().unwrap(), Direction::Render);
    let path: Vec<u16> = path.encode_utf16().chain(std::iter::once(0)).collect();
    let handler: IActivateAudioInterfaceCompletionHandler = IgnoreCompletion.into();
    let operation = unsafe {
        ActivateAudioInterfaceAsync(PCWSTR(path.as_ptr()), &IAudioClient::IID, None, &handler)
    }
    .unwrap();
    let agile = agility(&operation).is_some();
    // Windows may read the path until the activation is done.
    let (mut result, mut client) = (HRESULT::default(), None);
    while unsafe { operation.GetActivateResult(&mut result, &mut client) } == E_ILLEGAL_METHOD_CALL
    {
        std::thread::sleep(std::time::Duration::from_millis(10));
    }
    assert!(agile);
}
