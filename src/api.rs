use crate::bindings::{
    AUDCLNT_BUFFERFLAGS_DATA_DISCONTINUITY, AUDCLNT_BUFFERFLAGS_SILENT,
    AUDCLNT_BUFFERFLAGS_TIMESTAMP_ERROR, AUDCLNT_E_BUFFER_SIZE_NOT_ALIGNED,
    AUDCLNT_SHAREMODE_EXCLUSIVE, AUDCLNT_SHAREMODE_SHARED, AUDCLNT_STREAMFLAGS_AUTOCONVERTPCM,
    AUDCLNT_STREAMFLAGS_EVENTCALLBACK, AUDCLNT_STREAMFLAGS_LOOPBACK,
    AUDCLNT_STREAMFLAGS_SRC_DEFAULT_QUALITY, AUDCLNT_STREAMOPTIONS,
    AUDCLNT_STREAMOPTIONS_AMBISONICS, AUDCLNT_STREAMOPTIONS_MATCH_FORMAT,
    AUDCLNT_STREAMOPTIONS_NONE, AUDCLNT_STREAMOPTIONS_RAW, AUDIO_EFFECT, AUDIO_EFFECT_STATE_ON,
    AUDIO_EFFECT_TYPE_ACOUSTIC_ECHO_CANCELLATION, AUDIO_STREAM_CATEGORY,
    AUDIOCLIENT_ACTIVATION_PARAMS, AUDIOCLIENT_ACTIVATION_PARAMS_0,
    AUDIOCLIENT_ACTIVATION_TYPE_PROCESS_LOOPBACK, AUDIOCLIENT_PROCESS_LOOPBACK_PARAMS,
    ActivateAudioInterfaceAsync, AudioCategory_Alerts, AudioCategory_Communications,
    AudioCategory_FarFieldSpeech, AudioCategory_ForegroundOnlyMedia, AudioCategory_GameChat,
    AudioCategory_GameEffects, AudioCategory_GameMedia, AudioCategory_Media, AudioCategory_Movie,
    AudioCategory_Other, AudioCategory_SoundEffects, AudioCategory_Speech,
    AudioCategory_UniformSpeech, AudioCategory_VoiceTyping,
    AudioClientProperties as RawClientProperties, AudioSessionStateActive,
    AudioSessionStateExpired, AudioSessionStateInactive, BLOB, CLSCTX_ALL,
    COINIT_APARTMENTTHREADED, COINIT_MULTITHREADED, CloseHandle, CoCreateInstance, CoInitializeEx,
    CoTaskMemFree, CoUninitialize, CreateEventA, DEVICE_STATE_ACTIVE, DEVICE_STATE_DISABLED,
    DEVICE_STATE_NOTPRESENT, DEVICE_STATE_UNPLUGGED, DEVINTERFACE_AUDIO_CAPTURE,
    DEVINTERFACE_AUDIO_RENDER, E_ILLEGAL_METHOD_CALL, E_INVALIDARG, E_NOINTERFACE, E_POINTER,
    EDataFlow, ENDPOINT_HARDWARE_SUPPORT_METER, ENDPOINT_HARDWARE_SUPPORT_MUTE,
    ENDPOINT_HARDWARE_SUPPORT_VOLUME, ERole, FALSE, HANDLE, IAcousticEchoCancellationControl,
    IActivateAudioInterfaceAsyncOperation, IActivateAudioInterfaceCompletionHandler,
    IActivateAudioInterfaceCompletionHandler_Impl, IAudioCaptureClient, IAudioClient,
    IAudioClient2, IAudioClient3, IAudioClock, IAudioEffectsManager, IAudioEndpointVolume,
    IAudioEndpointVolumeCallback, IAudioMeterInformation, IAudioRenderClient, IAudioSessionControl,
    IAudioSessionControl2, IAudioSessionEnumerator, IAudioSessionEvents, IAudioSessionManager,
    IAudioSessionManager2, IMMDevice, IMMDeviceCollection, IMMDeviceEnumerator, IMMEndpoint,
    IMMNotificationClient, MMDeviceEnumerator, PKEY_AudioEngine_DeviceFormat,
    PKEY_Device_DeviceDesc, PKEY_Device_FriendlyName, PKEY_DeviceInterface_FriendlyName,
    PROCESS_LOOPBACK_MODE_EXCLUDE_TARGET_PROCESS_TREE,
    PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE, PROPERTYKEY, PROPVARIANT, PropVariantClear,
    PropVariantToStringAlloc, S_OK, STGM_READ, StringFromIID,
    VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK, VT_BLOB, WAIT_OBJECT_0, WAVEFORMATEX,
    WaitForSingleObject, eCapture, eCommunications, eConsole, eMultimedia, eRender, out,
    out_interface, tagPROPVARIANT_0, tagPROPVARIANT_0_0, tagPROPVARIANT_0_0_0,
};
use num_integer::Integer;
use std::cmp;
use std::collections::VecDeque;
use std::ffi::c_void;
use std::iter::FusedIterator;
use std::mem::{self, ManuallyDrop, size_of};
use std::pin::Pin;
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};
use std::task::{Context, Poll, Waker};
use std::{fmt, ptr, slice};
use windows_core::{
    GUID, HRESULT, HSTRING, IUnknown, Interface, PCSTR, PCWSTR, PWSTR, Ref, implement,
};

use crate::{
    AudioSessionEvents, DeviceEventCallbacks, EndpointVolumeCallback, EventCallbacks,
    NotificationClient, WasapiError, WaveFormat, make_channelmasks,
};

pub(crate) type WasapiRes<T> = Result<T, WasapiError>;

/// Initializes COM on the calling thread in the multithreaded apartment (MTA).
///
/// This is a plain call to [`CoInitializeEx`] with `COINIT_MULTITHREADED`,
/// and the `HRESULT` is returned as is.
/// It is only a convenience, so that a small program doesn't need the `windows` crate
/// just for this call.
///
/// This crate never initializes COM by itself.
/// Initializing COM, choosing the apartment type, and keeping COM alive for as long as
/// any object from this crate is in use are all up to the application.
/// See [Initializing the COM Library] and [Processes, Threads, and Apartments].
///
/// [`CoInitializeEx`]: https://learn.microsoft.com/en-us/windows/win32/api/combaseapi/nf-combaseapi-coinitializeex
/// [Initializing the COM Library]: https://learn.microsoft.com/en-us/windows/win32/learnwin32/initializing-the-com-library
/// [Processes, Threads, and Apartments]: https://learn.microsoft.com/en-us/windows/win32/com/processes--threads--and-apartments
#[deprecated(since = "0.29.0", note = "use `windows_core::init_mta` instead")]
pub fn initialize_mta() -> HRESULT {
    unsafe { CoInitializeEx(None, COINIT_MULTITHREADED) }
}

/// Initializes COM on the calling thread in a single-threaded apartment (STA).
///
/// This is a plain call to [`CoInitializeEx`] with `COINIT_APARTMENTTHREADED`,
/// and the `HRESULT` is returned as is.
/// It is only a convenience, so that a small program doesn't need the `windows` crate
/// just for this call.
///
/// This crate never initializes COM by itself.
/// Initializing COM, choosing the apartment type, and keeping COM alive for as long as
/// any object from this crate is in use are all up to the application.
/// See [Initializing the COM Library] and [Processes, Threads, and Apartments].
///
/// [`CoInitializeEx`]: https://learn.microsoft.com/en-us/windows/win32/api/combaseapi/nf-combaseapi-coinitializeex
/// [Initializing the COM Library]: https://learn.microsoft.com/en-us/windows/win32/learnwin32/initializing-the-com-library
/// [Processes, Threads, and Apartments]: https://learn.microsoft.com/en-us/windows/win32/com/processes--threads--and-apartments
#[deprecated(
    since = "0.29.0",
    note = "use `windows_core::init_sta` instead, and keep the guard it returns alive"
)]
pub fn initialize_sta() -> HRESULT {
    unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) }
}

/// Closes COM on the calling thread.
///
/// This is a plain call to [`CoUninitialize`].
/// Most programs don't need it.
/// COM is cleaned up when the process exits,
/// and an initialization that is never closed only keeps the COM library loaded.
///
/// This crate never initializes or closes COM by itself, managing COM is up to the application.
/// See [Initializing the COM Library] and [Processes, Threads, and Apartments].
///
/// # Safety
///
/// - The call must balance an earlier successful [`initialize_mta`], [`initialize_sta`]
///   or `CoInitializeEx` call on the same thread.
///   A call that returned `S_FALSE` counts as successful and needs balancing too.
/// - Every object from this crate created in the apartment must be dropped before the call,
///   unless something else keeps the apartment alive.
///   When the last initialization of an apartment is closed, COM tears the apartment down and
///   may unload the libraries behind its objects.
///   Using or dropping such an object afterwards is undefined behaviour.
///
/// [`CoUninitialize`]: https://learn.microsoft.com/en-us/windows/win32/api/combaseapi/nf-combaseapi-couninitialize
/// [Initializing the COM Library]: https://learn.microsoft.com/en-us/windows/win32/learnwin32/initializing-the-com-library
/// [Processes, Threads, and Apartments]: https://learn.microsoft.com/en-us/windows/win32/com/processes--threads--and-apartments
#[deprecated(
    since = "0.29.0",
    note = "not needed after `windows_core::init_mta`, and the guard from `windows_core::init_sta` closes COM when dropped"
)]
pub unsafe fn deinitialize() {
    unsafe { CoUninitialize() }
}

/// Audio direction, playback or capture.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum Direction {
    Render,
    Capture,
}

impl fmt::Display for Direction {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Direction::Render => write!(f, "Render"),
            Direction::Capture => write!(f, "Capture"),
        }
    }
}

impl Direction {
    pub(crate) fn from_edataflow(value: EDataFlow) -> WasapiRes<Self> {
        #[allow(non_upper_case_globals)]
        match value {
            eRender => Ok(Self::Render),
            eCapture => Ok(Self::Capture),
            // eAll => All/Both,
            x => Err(WasapiError::IllegalDeviceDirection(x)),
        }
    }

    pub(crate) fn to_edataflow(self) -> EDataFlow {
        match self {
            Direction::Capture => eCapture,
            Direction::Render => eRender,
        }
    }
}

/// Wrapper for [ERole](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/ne-mmdeviceapi-erole).
/// Console is the role used by most applications
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum Role {
    Console,
    Multimedia,
    Communications,
}

impl fmt::Display for Role {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Role::Console => write!(f, "Console"),
            Role::Multimedia => write!(f, "Multimedia"),
            Role::Communications => write!(f, "Communications"),
        }
    }
}

impl Role {
    pub(crate) fn from_erole(value: ERole) -> WasapiRes<Self> {
        #[allow(non_upper_case_globals)]
        match value {
            eConsole => Ok(Self::Console),
            eMultimedia => Ok(Self::Multimedia),
            eCommunications => Ok(Self::Communications),
            x => Err(WasapiError::IllegalDeviceRole(x)),
        }
    }

    pub(crate) fn to_erole(self) -> ERole {
        match self {
            Role::Communications => eCommunications,
            Role::Multimedia => eMultimedia,
            Role::Console => eConsole,
        }
    }
}

/// Helper enum for initializing an [AudioClient].
/// There are four main modes that can be specified,
/// corresponding to the four possible combinations of sharing mode and timing.
/// The enum variants only expose the parameters that can be set in each mode.
///
/// See the documentation of [AudioClient::initialize_client()]
/// for a description of the sharing and timing modes,
/// and how to choose between them.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum StreamMode {
    /// Shared mode using polling for timing.
    /// The parameters that can be set are the device buffer duration (in units of 100 ns)
    /// and whether automatic format conversion should be enabled.
    /// The audio engine decides the period, and this cannot be changed.
    PollingShared {
        autoconvert: bool,
        buffer_duration_hns: i64,
    },
    /// Exclusive mode using polling for timing.
    /// Both device period and buffer duration are given, in units of 100 ns.
    PollingExclusive {
        buffer_duration_hns: i64,
        period_hns: i64,
    },
    /// Shared mode using event driven timing.
    /// The parameters that can be set are the device buffer duration (in units of 100 ns)
    /// and whether automatic format conversion should be enabled.
    /// The audio engine decides the period, and this cannot be changed.
    ///
    /// The [IAudioClient::Initialize](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-initialize)
    /// docs say the buffer duration must be 0 in this mode.
    /// Windows does not enforce this, and uses a nonzero value as the requested buffer size.
    /// The buffer gets the larger of the request and the engine minimum,
    /// while events still arrive once per engine period.
    /// Use 0 for the minimum buffer, or a larger value for more headroom.
    /// Note that the larger buffer relies on behaviour that Microsoft does not document.
    EventsShared {
        autoconvert: bool,
        buffer_duration_hns: i64,
    },
    /// Exclusive mode using event driven timing.
    /// The period and buffer duration must be set to the same value.
    /// Only device period is given here, in units of 100 ns.
    /// [AudioClient::initialize_client] can change it to a size the driver accepts.
    EventsExclusive { period_hns: i64 },
}

/// Sharemode for device.
/// See the documentation of [AudioClient::initialize_client()]
/// for a description of the two sharing modes.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum ShareMode {
    Shared,
    Exclusive,
}

/// Timing mode for device.
/// See the documentation of [AudioClient::initialize_client()]
/// for a description of the two timing modes.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum TimingMode {
    Polling,
    Events,
}

impl fmt::Display for ShareMode {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            ShareMode::Shared => write!(f, "Shared"),
            ShareMode::Exclusive => write!(f, "Exclusive"),
        }
    }
}

impl fmt::Display for TimingMode {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            TimingMode::Polling => write!(f, "Polling"),
            TimingMode::Events => write!(f, "Events"),
        }
    }
}

/// Sample type, float or integer
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum SampleType {
    Float,
    Int,
}

impl fmt::Display for SampleType {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            SampleType::Float => write!(f, "Float"),
            SampleType::Int => write!(f, "Int"),
        }
    }
}

/// Possible states for an [AudioSessionControl], an enum representing the
/// [AudioSessionStateXxx constants](https://learn.microsoft.com/en-us/windows/win32/api/audiosessiontypes/ne-audiosessiontypes-audiosessionstate)
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum SessionState {
    /// The audio session is active. (At least one of the streams in the session is running.)
    Active,
    /// The audio session is inactive. (It contains at least one stream, but none of the streams in the session is currently running.)
    Inactive,
    /// The audio session has expired. (It contains no streams.)
    Expired,
}

impl fmt::Display for SessionState {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            SessionState::Active => write!(f, "Active"),
            SessionState::Inactive => write!(f, "Inactive"),
            SessionState::Expired => write!(f, "Expired"),
        }
    }
}

/// Possible states for an `IMMDevice`, an enum representing the
/// [DEVICE_STATE_XXX constants](https://learn.microsoft.com/en-us/windows/win32/coreaudio/device-state-xxx-constants)
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub enum DeviceState {
    /// The audio endpoint device is active. That is, the audio adapter that connects to the
    /// endpoint device is present and enabled. In addition, if the endpoint device plugs int
    /// a jack on the adapter, then the endpoint device is plugged in.
    Active,
    /// The audio endpoint device is disabled. The user has disabled the device in the Windows
    /// multimedia control panel, Mmsys.cpl
    Disabled,
    /// The audio endpoint device is not present because the audio adapter that connects to the
    /// endpoint device has been removed from the system, or the user has disabled the adapter
    /// device in Device Manager.
    NotPresent,
    /// The audio endpoint device is unplugged. The audio adapter that contains the jack for the
    /// endpoint device is present and enabled, but the endpoint device is not plugged into the
    /// jack. Only a device with jack-presence detection can be in this state.
    Unplugged,
}

impl fmt::Display for DeviceState {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            DeviceState::Active => write!(f, "Active"),
            DeviceState::Disabled => write!(f, "Disabled"),
            DeviceState::NotPresent => write!(f, "NotPresent"),
            DeviceState::Unplugged => write!(f, "Unplugged"),
        }
    }
}

impl DeviceState {
    /// Convert a `DEVICE_STATE_XXX` value, which Windows hands over as a `u32`.
    pub(crate) fn from_device_state(value: u32) -> WasapiRes<Self> {
        match value {
            DEVICE_STATE_ACTIVE => Ok(Self::Active),
            DEVICE_STATE_DISABLED => Ok(Self::Disabled),
            DEVICE_STATE_NOTPRESENT => Ok(Self::NotPresent),
            DEVICE_STATE_UNPLUGGED => Ok(Self::Unplugged),
            _ => Err(WasapiError::IllegalDeviceState(value)),
        }
    }
}

/// Take a reference of our own to a COM object given by a borrowed raw interface pointer,
/// and look up the interface `T` on it.
///
/// # Safety
///
/// `ptr` must be null, or point to a live COM interface.
unsafe fn cast_raw<T: Interface>(ptr: *mut c_void) -> WasapiRes<T> {
    let unknown = unsafe { IUnknown::from_raw_borrowed(&ptr) }
        .ok_or_else(|| windows_core::Error::from(E_POINTER))?;
    Ok(unknown.cast()?)
}

/// Convert a [PWSTR] that was allocated by a Windows API to a String,
/// and free the memory that the pointer refers to.
fn take_pwstr(pwstr: PWSTR) -> WasapiRes<String> {
    let value = unsafe { pwstr.to_string() };
    unsafe { CoTaskMemFree(pwstr.0.cast()) };
    Ok(value?)
}

/// Calculate a period in units of 100ns that corresponds to the given number of buffer frames at the given sample rate.
/// See the [IAudioClient documentation](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-initialize#remarks).
pub fn calculate_period_100ns(frames: i64, samplerate: i64) -> i64 {
    ((10000.0 * 1000.0 / samplerate as f64 * frames as f64) + 0.5) as i64
}

// SAFETY:
// The COM objects in these wrappers are agile.
// They implement `IAgileObject` or marshal with the free-threaded marshaler,
// so they can be called directly from any thread, also from several at once.
// Windows does not document this, but too much existing code relies on it for it to change,
// and `tests/device/agility.rs` checks it.
// The wrappers have no state of their own that a `&self` method changes.
//
// This holds for the objects that Windows creates.
// An object from anywhere else can only get in through `Device::from_raw` or
// `AudioClient::from_raw`, and their safety contracts require it to be agile,
// together with everything it hands out.
//
// `EventRegistration`, `DeviceEventRegistration` and `EndpointVolumeRegistration` also hold
// the callback object of the crate. `#[implement]` makes it agile, and requires it to be
// `Send` and `Sync`.
//
// `PendingActivation` holds an `IActivateAudioInterfaceAsyncOperation`, which is agile too.
//
// `Device` and `DeviceCollection` are left out, since `IMMDevice` and `IMMDeviceCollection`
// are not agile, and have no proxy that could marshal them either.
unsafe impl Send for DeviceEnumerator {}
unsafe impl Sync for DeviceEnumerator {}
unsafe impl Send for DeviceEventRegistration {}
unsafe impl Sync for DeviceEventRegistration {}
unsafe impl Send for AudioClient {}
unsafe impl Sync for AudioClient {}
unsafe impl Send for AudioRenderClient {}
unsafe impl Sync for AudioRenderClient {}
unsafe impl Send for AudioCaptureClient {}
unsafe impl Sync for AudioCaptureClient {}
unsafe impl Send for AudioClock {}
unsafe impl Sync for AudioClock {}
unsafe impl Send for AudioSessionManager {}
unsafe impl Sync for AudioSessionManager {}
unsafe impl Send for AudioSessionEnumerator {}
unsafe impl Sync for AudioSessionEnumerator {}
unsafe impl Send for AudioSessionControl {}
unsafe impl Sync for AudioSessionControl {}
unsafe impl Send for EventRegistration {}
unsafe impl Sync for EventRegistration {}
unsafe impl Send for AudioMeterInformation {}
unsafe impl Sync for AudioMeterInformation {}
unsafe impl Send for AudioEndpointVolume {}
unsafe impl Sync for AudioEndpointVolume {}
unsafe impl Send for EndpointVolumeRegistration {}
unsafe impl Sync for EndpointVolumeRegistration {}
unsafe impl Send for AudioEffectsManager {}
unsafe impl Sync for AudioEffectsManager {}
unsafe impl Send for AcousticEchoCancellationControl {}
unsafe impl Sync for AcousticEchoCancellationControl {}
unsafe impl Send for PendingActivation {}
unsafe impl Sync for PendingActivation {}

/// Struct wrapping an [IMMDeviceEnumerator](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nn-mmdeviceapi-immdeviceenumerator)
#[derive(Debug)]
pub struct DeviceEnumerator {
    enumerator: IMMDeviceEnumerator,
}

impl DeviceEnumerator {
    /// Create a new [DeviceEnumerator]
    pub fn new() -> WasapiRes<DeviceEnumerator> {
        let enumerator: IMMDeviceEnumerator =
            unsafe { CoCreateInstance(&MMDeviceEnumerator, None, CLSCTX_ALL)? };
        Ok(DeviceEnumerator { enumerator })
    }

    /// Get an `IMMDeviceCollection` of all active playback or capture devices
    pub fn get_device_collection(&self, direction: Direction) -> WasapiRes<DeviceCollection> {
        let dir = direction.to_edataflow();
        let devs = out_interface(|p| unsafe {
            self.enumerator
                .EnumAudioEndpoints(dir, DEVICE_STATE_ACTIVE, p)
        })?;
        Ok(DeviceCollection {
            collection: devs,
            direction,
        })
    }

    /// Get the current default playback or capture device for the console role.
    ///
    /// A stream opened on this device does __not__ move to another device
    /// if the default is changed.
    /// For a stream that follows the default device,
    /// see [AudioClient::new_default_device_client].
    pub fn get_default_device(&self, direction: Direction) -> WasapiRes<Device> {
        self.get_default_device_for_role(direction, Role::Console)
    }

    /// Get the current default playback or capture device for a specific role.
    ///
    /// As for [DeviceEnumerator::get_default_device], a stream opened on this device
    /// does __not__ move to another device if the default is changed.
    pub fn get_default_device_for_role(
        &self,
        direction: Direction,
        role: Role,
    ) -> WasapiRes<Device> {
        let dir = direction.to_edataflow();
        let e_role = role.to_erole();

        let device =
            out_interface(|p| unsafe { self.enumerator.GetDefaultAudioEndpoint(dir, e_role, p) })?;

        let dev = Device { device, direction };
        debug!("default device {:?}", dev.get_friendlyname());
        Ok(dev)
    }

    /// Get the device of a given Id. The Id can be obtained by calling [Device::get_id()]
    pub fn get_device(&self, device_id: &str) -> WasapiRes<Device> {
        // Keep the HSTRING in a variable, to make sure it outlives the call to GetDevice.
        let w_id = HSTRING::from(device_id);
        let immdevice = out_interface(|p| unsafe { self.enumerator.GetDevice(&w_id, p) })?;
        let device = Device::from_immdevice(immdevice)?;
        Ok(device)
    }

    /// Register to receive notifications when audio endpoint devices are
    /// added or removed, when the state or properties of a device change,
    /// or when a different device becomes the default.
    /// Returns a [DeviceEventRegistration] struct.
    /// The notifications are unregistered when this struct is dropped.
    /// Make sure to store the [DeviceEventRegistration] in a variable that remains
    /// in scope for as long as the event notifications are needed.
    ///
    /// The function takes ownership of the provided [DeviceEventCallbacks].
    ///
    /// The callbacks are called from a thread owned by the Windows audio system.
    /// They should return quickly, and must not call back into the
    /// [DeviceEnumerator] that they were registered on.
    pub fn register_notification_callback(
        &self,
        callbacks: DeviceEventCallbacks,
    ) -> WasapiRes<DeviceEventRegistration> {
        let client: IMMNotificationClient = NotificationClient::new(callbacks).into();

        match unsafe {
            self.enumerator
                .RegisterEndpointNotificationCallback(&client)
                .ok()
        } {
            Ok(()) => Ok(DeviceEventRegistration {
                client,
                enumerator: self.enumerator.clone(),
            }),
            Err(err) => Err(WasapiError::RegisterNotifications(err)),
        }
    }
}

/// Struct for keeping track of the registered device notifications.
#[derive(Debug)]
pub struct DeviceEventRegistration {
    client: IMMNotificationClient,
    enumerator: IMMDeviceEnumerator,
}

impl Drop for DeviceEventRegistration {
    fn drop(&mut self) {
        let _ = unsafe {
            self.enumerator
                .UnregisterEndpointNotificationCallback(&self.client)
                .ok()
        };
    }
}

/// Struct wrapping an [IMMDeviceCollection](https://docs.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nn-mmdeviceapi-immdevicecollection).
///
/// Not `Send`, for the same reason as [Device].
#[derive(Debug)]
pub struct DeviceCollection {
    collection: IMMDeviceCollection,
    direction: Direction,
}

impl DeviceCollection {
    /// Get the number of devices in an `IMMDeviceCollection`
    pub fn get_nbr_devices(&self) -> WasapiRes<u32> {
        let count = out(|p| unsafe { self.collection.GetCount(p) })?;
        Ok(count)
    }

    /// Get a device from an `IMMDeviceCollection` using index
    pub fn get_device_at_index(&self, idx: u32) -> WasapiRes<Device> {
        let device = out_interface(|p| unsafe { self.collection.Item(idx, p) })?;
        Ok(Device {
            device,
            direction: self.direction,
        })
    }

    /// Get a device from an `IMMDeviceCollection` using name
    pub fn get_device_with_name(&self, name: &str) -> WasapiRes<Device> {
        let count = self.get_nbr_devices()?;
        trace!("nbr devices {count}");
        for n in 0..count {
            let device = self.get_device_at_index(n)?;
            let devname = device.get_friendlyname()?;
            if name == devname {
                return Ok(device);
            }
        }
        Err(WasapiError::DeviceNotFound(name.to_owned()))
    }

    /// Get the direction for this [DeviceCollection]
    pub fn get_direction(&self) -> Direction {
        self.direction
    }
}

/// Iterator for [DeviceCollection]
///
/// The number of devices is read once, when the iterator is created.
/// If reading it fails, the iterator yields that error as its only item.
#[derive(Debug)]
pub struct DeviceCollectionIter<'a> {
    collection: &'a DeviceCollection,
    index: u32,
    count: u32,
    error: Option<WasapiError>,
}

impl Iterator for DeviceCollectionIter<'_> {
    type Item = WasapiRes<Device>;

    fn next(&mut self) -> Option<Self::Item> {
        if let Some(err) = self.error.take() {
            return Some(Err(err));
        }
        if self.index < self.count {
            let device = self.collection.get_device_at_index(self.index);
            self.index += 1;
            Some(device)
        } else {
            None
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        let remaining = (self.count - self.index) as usize + usize::from(self.error.is_some());
        (remaining, Some(remaining))
    }
}

impl ExactSizeIterator for DeviceCollectionIter<'_> {}

impl FusedIterator for DeviceCollectionIter<'_> {}

/// Implement iterator for [DeviceCollection]
impl<'a> IntoIterator for &'a DeviceCollection {
    type Item = WasapiRes<Device>;
    type IntoIter = DeviceCollectionIter<'a>;

    fn into_iter(self) -> Self::IntoIter {
        let (count, error) = match self.get_nbr_devices() {
            Ok(count) => (count, None),
            Err(err) => (0, Some(err)),
        };
        DeviceCollectionIter {
            collection: self,
            index: 0,
            count,
            error,
        }
    }
}

/// Struct wrapping an [IMMDevice](https://docs.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nn-mmdeviceapi-immdevice).
///
/// Cloning is cheap, it adds a reference to the same COM object.
///
/// A [Device] is not `Send`, since an `IMMDevice` is neither agile nor marshalable,
/// so it has to stay in the apartment it was created in.
/// To use the device on another thread, send its id from [Device::get_id]
/// and look it up there with [DeviceEnumerator::get_device].
/// The [AudioClient] and the other objects that a [Device] hands out are `Send`,
/// so creating the client first and sending that works too.
#[derive(Clone, Debug)]
pub struct Device {
    device: IMMDevice,
    direction: Direction,
}

impl Device {
    /// Attempts to build a [Device] from a supplied `IMMDevice`,
    /// querying the endpoint for its data flow direction.
    fn from_immdevice(device: IMMDevice) -> WasapiRes<Device> {
        let endpoint: IMMEndpoint = device.cast()?;
        let direction = Direction::from_edataflow(out(|p| unsafe { endpoint.GetDataFlow(p) })?)?;

        Ok(Device { device, direction })
    }

    /// Build a [Device] from a raw COM interface pointer to an endpoint device
    /// that was obtained some other way.
    ///
    /// The pointer is borrowed. The [Device] takes a reference of its own,
    /// so the caller keeps, and must still release, the reference it holds.
    /// The pointer may be to any interface of the object,
    /// the `IMMDevice` interface is looked up with `QueryInterface`,
    /// and an object that has none gives an `E_NOINTERFACE` error.
    /// A null pointer gives an `E_POINTER` error.
    /// The direction is read from the endpoint.
    ///
    /// The raw pointer keeps this independent of any particular Windows binding crate.
    /// With the `windows` crate, `Interface::as_raw` gives such a pointer.
    ///
    /// # Safety
    ///
    /// `ptr` must be null, or point to a live COM interface.
    ///
    /// The [AudioClient] and the other objects that the device activates are `Send` and
    /// `Sync`, so they must be
    /// [agile](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-iagileobject).
    /// The ones that Windows activates are.
    /// A device implemented by anyone else must also hand out only agile objects.
    pub unsafe fn from_raw(ptr: *mut c_void) -> WasapiRes<Device> {
        let device: IMMDevice = unsafe { cast_raw(ptr)? };
        Device::from_immdevice(device)
    }

    /// Returns the raw `IMMDevice` interface pointer of this [Device],
    /// for reaching the endpoint services and properties that this crate does not wrap.
    /// `Activate` reaches any service of the endpoint, `IAudioEndpointVolume` and
    /// `IDeviceTopology` for instance, and `OpenPropertyStore` reads any property.
    ///
    /// The pointer is borrowed, and stays valid only as long as the [Device] does.
    /// To keep the interface for longer, take a reference of its own,
    /// for example with `IMMDevice::from_raw_borrowed(&ptr).cloned()` in the `windows` crate.
    /// Using it at all needs `unsafe` code, which is where the COM rules land.
    /// An `IMMDevice` is neither agile nor marshalable, so it has to be used in the
    /// apartment it was created in.
    /// The interfaces activated from it are objects of their own,
    /// and those that this crate wraps are agile.
    /// A [Device] caches nothing that the interface can change,
    /// so unlike [AudioClient::as_raw] this one needs no care beyond that.
    pub fn as_raw(&self) -> *mut c_void {
        self.device.as_raw()
    }

    /// Get an `IAudioClient` from an `IMMDevice`.
    ///
    /// The client is tied to this endpoint.
    /// This matters when the [Device] is the default device from
    /// [DeviceEnumerator::get_default_device].
    /// A stream opened this way does __not__ follow the default device.
    /// When the user picks another default device, the stream stays on the old one,
    /// or fails if that endpoint goes away.
    /// This is usually not what an application that plays to or records from
    /// "the default device" wants.
    /// Use [AudioClient::new_default_device_client] for that,
    /// and use this method when the stream should stay on one specific endpoint.
    pub fn get_iaudioclient(&self) -> WasapiRes<AudioClient> {
        let audio_client = unsafe { self.device.Activate::<IAudioClient>(CLSCTX_ALL, None)? };
        Ok(AudioClient {
            client: audio_client,
            direction: self.direction,
            sharemode: None,
            timingmode: None,
            bytes_per_frame: None,
            // Without an id, initialize_client can't retry.
            origin: self.get_id().ok().map(Origin::Endpoint),
            properties: None,
        })
    }

    /// Get the [DataRange](crate::DataRange)s that the driver declares for this device.
    ///
    /// The ranges are an upper bound on what the device supports,
    /// see [DataRange](crate::DataRange) for the details and the limitations.
    /// They can be used to narrow down the search of a [CapabilityProbe](crate::CapabilityProbe).
    ///
    /// This needs a device that is backed by a driver with a kernel streaming filter.
    /// Being virtual is no obstacle, a virtual cable with a normal driver
    /// declares its ranges like any sound card does.
    /// A device without such a filter, a remote desktop endpoint for instance,
    /// has nothing to ask, and then this returns an error or an empty list.
    ///
    /// This works even for a device that cannot be opened for streaming,
    /// an unplugged headset for example, since it asks the driver and not the endpoint.
    pub fn get_data_ranges(&self) -> WasapiRes<Vec<crate::DataRange>> {
        crate::dataranges::read_data_ranges(&self.device, self.direction)
    }

    /// Gets an `IAudioSessionManager` from an `IMMDevice`
    pub fn get_iaudiosessionmanager(&self) -> WasapiRes<AudioSessionManager> {
        let session_manager = unsafe {
            self.device
                .Activate::<IAudioSessionManager>(CLSCTX_ALL, None)?
        };
        Ok(AudioSessionManager { session_manager })
    }

    /// Get the [AudioMeterInformation] for reading the peak values of this device.
    /// This measures the combined streams of all sessions on the device.
    pub fn get_audiometerinformation(&self) -> WasapiRes<AudioMeterInformation> {
        let meter = unsafe {
            self.device
                .Activate::<IAudioMeterInformation>(CLSCTX_ALL, None)?
        };
        Ok(AudioMeterInformation { meter })
    }

    /// Get the [AudioEndpointVolume] for controlling the volume of this device.
    pub fn get_audioendpointvolume(&self) -> WasapiRes<AudioEndpointVolume> {
        let volume = unsafe {
            self.device
                .Activate::<IAudioEndpointVolume>(CLSCTX_ALL, None)?
        };
        Ok(AudioEndpointVolume { volume })
    }

    /// Read state from an `IMMDevice`
    pub fn get_state(&self) -> WasapiRes<DeviceState> {
        let state = out(|p| unsafe { self.device.GetState(p) })?;
        trace!("state: {state:?}");
        DeviceState::from_device_state(state)
    }

    /// Read the friendly name of the endpoint device (for example, "Speakers (XYZ Audio Adapter)")
    pub fn get_friendlyname(&self) -> WasapiRes<String> {
        self.get_string_property(&PKEY_Device_FriendlyName)
    }

    /// Read the friendly name of the audio adapter to which the endpoint device is attached (for example, "XYZ Audio Adapter")
    pub fn get_interface_friendlyname(&self) -> WasapiRes<String> {
        self.get_string_property(&PKEY_DeviceInterface_FriendlyName)
    }

    /// Read the device description of the endpoint device (for example, "Speakers")
    pub fn get_description(&self) -> WasapiRes<String> {
        self.get_string_property(&PKEY_Device_DeviceDesc)
    }

    /// Read the device format of the endpoint device, which is the format that the user has selected for the stream
    /// that flows between the audio engine and the audio endpoint device when the device operates in shared mode.
    pub fn get_device_format(&self) -> WasapiRes<WaveFormat> {
        let data = self.get_blob_property(&PKEY_AudioEngine_DeviceFormat)?;
        // PKEY_AudioEngine_DeviceFormat contains a WAVEFORMATEX/WAVEFORMATEXTENSIBLE blob:
        // https://learn.microsoft.com/en-us/windows/win32/coreaudio/pkey-audioengine-deviceformat
        // The blob can be byte-aligned only, so parse without creating aligned references.
        WaveFormat::parse_from_blob_bytes(&data)
    }

    /// Read a string property from an `IMMDevice`
    fn get_string_property(&self, key: &PROPERTYKEY) -> WasapiRes<String> {
        self.get_property(key, Self::parse_string_property)
    }

    /// Read a BLOB property from an `IMMDevice`
    fn get_blob_property(&self, key: &PROPERTYKEY) -> WasapiRes<Vec<u8>> {
        self.get_property(key, Self::parse_blob_property)
    }

    /// Read a property from an `IMMDevice` and parse it
    fn get_property<T>(
        &self,
        key: &PROPERTYKEY,
        parse: impl FnOnce(&PROPVARIANT) -> WasapiRes<T>,
    ) -> WasapiRes<T> {
        let store = out_interface(|p| unsafe { self.device.OpenPropertyStore(STGM_READ, p) })?;
        let mut prop = out(|p| unsafe { store.GetValue(key, p) })?;
        let ret = parse(&prop);
        unsafe { PropVariantClear(&mut prop) }.ok()?;
        ret
    }

    /// Parse a device string property to String
    fn parse_string_property(prop: &PROPVARIANT) -> WasapiRes<String> {
        let propstr = out(|p| unsafe { PropVariantToStringAlloc(prop, p) })?;
        let name = take_pwstr(propstr)?;
        trace!("name: {name}");
        Ok(name)
    }

    /// Parse a device blob property to Vec<u8>
    fn parse_blob_property(prop: &PROPVARIANT) -> WasapiRes<Vec<u8>> {
        if unsafe { prop.Anonymous.Anonymous.vt } != VT_BLOB {
            return Err(windows_core::Error::from(E_INVALIDARG).into());
        }
        let blob = unsafe { prop.Anonymous.Anonymous.Anonymous.blob };
        let blob_slice = unsafe { slice::from_raw_parts(blob.pBlobData, blob.cbSize as usize) };
        let data = blob_slice.to_vec();
        Ok(data)
    }

    /// Get the Id of an `IMMDevice`
    pub fn get_id(&self) -> WasapiRes<String> {
        let idstr = out(|p| unsafe { self.device.GetId(p) })?;
        let id = take_pwstr(idstr)?;
        trace!("id: {id}");
        Ok(id)
    }

    /// Get the direction for this Device
    pub fn get_direction(&self) -> Direction {
        self.direction
    }
}

/// Process loopback activation parameters, and the `PROPVARIANT` that points at them.
struct LoopbackParams {
    params: AUDIOCLIENT_ACTIVATION_PARAMS,
    prop: PROPVARIANT,
}

// SAFETY: the only pointer inside points into the same box,
// and nothing but Windows reads the fields once the box is built.
unsafe impl Send for LoopbackParams {}
unsafe impl Sync for LoopbackParams {}

fn lock(waker: &Mutex<Waker>) -> MutexGuard<'_, Waker> {
    waker.lock().unwrap_or_else(PoisonError::into_inner)
}

/// The completion handler. It wakes the task that polls,
/// and owns the path and the parameters, since Windows does not say how long it reads them.
#[implement(IActivateAudioInterfaceCompletionHandler)]
struct Handler {
    waker: Arc<Mutex<Waker>>,
    _path: HSTRING,
    _params: Option<Box<LoopbackParams>>,
}

impl IActivateAudioInterfaceCompletionHandler_Impl for Handler_Impl {
    fn ActivateCompleted(&self, _operation: Ref<IActivateAudioInterfaceAsyncOperation>) -> HRESULT {
        let waker = lock(&self.waker).clone();
        waker.wake();
        S_OK
    }
}

/// The client from a finished activation, or `None` while it is still running.
fn activated_client(
    operation: &IActivateAudioInterfaceAsyncOperation,
) -> Option<WasapiRes<IAudioClient>> {
    let mut client: Option<IUnknown> = None;
    let mut result = HRESULT::default();
    let call = unsafe { operation.GetActivateResult(&mut result, &mut client) };
    if call == E_ILLEGAL_METHOD_CALL {
        return None;
    }
    let client = call
        .ok()
        .and(result.ok())
        .and_then(|()| client.ok_or(E_POINTER.into()))
        .and_then(|client| client.cast());
    Some(client.map_err(WasapiError::from))
}

enum State {
    /// Not polled yet.
    Created {
        path: WasapiRes<HSTRING>,
        params: Option<Box<LoopbackParams>>,
    },
    /// Started, and waiting for Windows.
    Running {
        operation: IActivateAudioInterfaceAsyncOperation,
        waker: Arc<Mutex<Waker>>,
    },
    /// The result has been returned.
    Done,
}

/// Start the activation, with the handler waking `waker`.
fn start_activation(
    path: HSTRING,
    params: Option<Box<LoopbackParams>>,
    waker: &Waker,
) -> WasapiRes<State> {
    let path_ptr = PCWSTR(path.as_ptr());
    let prop = params.as_ref().map(|p| ptr::from_ref(&p.prop));
    let waker = Arc::new(Mutex::new(waker.clone()));
    let handler: IActivateAudioInterfaceCompletionHandler = Handler {
        waker: waker.clone(),
        _path: path,
        _params: params,
    }
    .into();
    // Windows holds a reference to the handler until the activation completes.
    let operation =
        unsafe { ActivateAudioInterfaceAsync(path_ptr, &IAudioClient::IID, prop, &handler) }?;
    Ok(State::Running { operation, waker })
}

/// An [AudioClient] activation through
/// [ActivateAudioInterfaceAsync](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nf-mmdeviceapi-activateaudiointerfaceasync).
///
/// Code that does not use async just calls [PendingActivation::join],
/// which starts the activation on the calling thread and returns the client,
/// and can skip the rest of this.
///
/// In async code, `.await` it instead.
/// The activation starts at the first poll, and every poll calls into Windows,
/// so the thread that polls needs COM initialised.
/// Dropping a [PendingActivation] after the first poll does not cancel the activation,
/// the client is just discarded.
#[must_use = "the activation does not start until it is awaited or joined"]
pub struct PendingActivation {
    state: State,
    direction: Direction,
    sharemode: Option<ShareMode>,
    origin: Option<Origin>,
}

impl fmt::Debug for PendingActivation {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("PendingActivation")
            .field("direction", &self.direction)
            .finish_non_exhaustive()
    }
}

impl PendingActivation {
    /// An activation of an [AudioClient]. `params` are for process loopback only.
    fn new(
        path: WasapiRes<HSTRING>,
        params: Option<Box<LoopbackParams>>,
        direction: Direction,
        sharemode: Option<ShareMode>,
    ) -> Self {
        // A process loopback client cannot be activated again from the path alone.
        let origin = match (&path, &params) {
            (Ok(path), None) => Some(Origin::Path(path.clone())),
            _ => None,
        };
        PendingActivation {
            state: State::Created { path, params },
            direction,
            sharemode,
            origin,
        }
    }

    /// Block until the activation is done, and return the client.
    pub fn join(self) -> WasapiRes<AudioClient> {
        pollster::block_on(self)
    }
}

impl Future for PendingActivation {
    type Output = WasapiRes<AudioClient>;

    fn poll(mut self: Pin<&mut Self>, cx: &mut Context<'_>) -> Poll<Self::Output> {
        let client = match mem::replace(&mut self.state, State::Done) {
            State::Created { path, params } => {
                self.state = start_activation(path?, params, cx.waker())?;
                return Poll::Pending;
            }
            State::Running { operation, waker } => {
                // The waker is updated before the result is checked,
                // so a completion in between still wakes the right task.
                lock(&waker).clone_from(cx.waker());
                let Some(client) = activated_client(&operation) else {
                    self.state = State::Running { operation, waker };
                    return Poll::Pending;
                };
                client?
            }
            State::Done => panic!("PendingActivation polled after it returned its result"),
        };
        Poll::Ready(Ok(AudioClient {
            client,
            direction: self.direction,
            sharemode: self.sharemode,
            timingmode: None,
            bytes_per_frame: None,
            origin: self.origin.take(),
            properties: None,
        }))
    }
}

/// Where an [AudioClient] was activated from, for the retry in [AudioClient::initialize_client].
/// The `IMMDevice` can't be kept, since it is not agile and [AudioClient] is `Send`.
#[derive(Debug)]
enum Origin {
    /// An endpoint id from `IMMDevice::GetId`.
    Endpoint(String),
    /// A device interface path for `ActivateAudioInterfaceAsync`.
    Path(HSTRING),
}

impl Origin {
    fn activate(&self, direction: Direction) -> WasapiRes<IAudioClient> {
        match self {
            Origin::Endpoint(id) => {
                let device = DeviceEnumerator::new()?.get_device(id)?;
                Ok(unsafe { device.device.Activate::<IAudioClient>(CLSCTX_ALL, None)? })
            }
            Origin::Path(path) => {
                let activation = PendingActivation::new(Ok(path.clone()), None, direction, None);
                Ok(activation.join()?.client)
            }
        }
    }
}

fn apply_properties(client: &IAudioClient, properties: &AudioClientProperties) -> WasapiRes<()> {
    let audio_client_2 = client.cast::<IAudioClient2>()?;
    unsafe { audio_client_2.SetClientProperties(&properties.0).ok()? };
    Ok(())
}

/// Struct wrapping an [IAudioClient](https://docs.microsoft.com/en-us/windows/win32/api/audioclient/nn-audioclient-iaudioclient).
#[derive(Debug)]
pub struct AudioClient {
    client: IAudioClient,
    direction: Direction,
    sharemode: Option<ShareMode>,
    timingmode: Option<TimingMode>,
    bytes_per_frame: Option<usize>,
    origin: Option<Origin>,
    /// Kept so that the retry in [AudioClient::initialize_client] can set them on the new client.
    properties: Option<AudioClientProperties>,
}

impl AudioClient {
    /// Creates a loopback capture [AudioClient] for a specific process.
    ///
    /// `include_tree` is equivalent to [PROCESS_LOOPBACK_MODE](https://learn.microsoft.com/en-us/windows/win32/api/audioclientactivationparams/ne-audioclientactivationparams-process_loopback_mode).
    /// If true, the loopback capture client will capture audio from the target process and all its child processes,
    /// if false only audio from the target process is captured.
    ///
    /// Additionally when calling [AudioClient::initialize_client] on the client returned by this method,
    /// the caller must use [Direction::Capture], and [ShareMode::Shared].
    /// Finally calls to [AudioClient::get_device_period] do not work,
    /// however the period passed by the caller to [AudioClient::initialize_client] is irrelevant.
    ///
    /// # Non-functional methods
    /// In process loopback mode, the functionality of the AudioClient is limited.
    /// The following methods either do not work, or return incorrect results:
    /// * `get_mixformat` just returns `Not implemented`.
    /// * `is_supported` just returns `Not implemented` even if the format and mode work.
    /// * `is_supported_exclusive_with_quirks` just returns `Unable to find a supported format`.
    /// * `get_device_period` just returns `Not implemented`.
    /// * `calculate_aligned_period_near` just returns `Not implemented` even for values that would later work.
    /// * `get_buffer_size` returns huge values like 3131961357 but no error.
    /// * `get_current_padding` just returns `Not implemented`.
    /// * `get_available_space_in_frames` just returns `Client has not been initialised` even if it has.
    /// * `get_audiorenderclient` just returns `No such interface supported`.
    /// * `get_audiosessioncontrol` just returns `No such interface supported`.
    /// * `get_audioclock` just returns `No such interface supported`.
    ///
    /// Note that [AudioClient::is_aec_supported] also needs an initialised client,
    /// in this mode as well as in the normal one.
    ///
    /// # Example
    /// Marked `no_run` because it needs a running audio service, which a build
    /// machine may not have. The behaviour is covered by the device backed tests.
    /// ```no_run
    /// use wasapi::{WaveFormat, SampleType, AudioClient, Direction, StreamMode};
    /// let desired_format = WaveFormat::new(32, 32, SampleType::Float, 44100, 2, None);
    /// let buffer_duration_hns = 200_000; // 20ms in hundreds of nanoseconds
    /// let autoconvert = true;
    /// let include_tree = false;
    /// let process_id = std::process::id();
    ///
    /// windows_core::init_mta().unwrap();
    /// let mut audio_client = AudioClient::new_application_loopback_client(process_id, include_tree).join().unwrap();
    /// let mode = StreamMode::EventsShared { autoconvert, buffer_duration_hns };
    /// audio_client.initialize_client(
    ///     &desired_format,
    ///     Direction::Capture,
    ///     mode,
    ///     None,
    /// ).unwrap();
    /// ```
    pub fn new_application_loopback_client(
        process_id: u32,
        include_tree: bool,
    ) -> PendingActivation {
        let mut params = Box::new(LoopbackParams {
            params: AUDIOCLIENT_ACTIVATION_PARAMS {
                ActivationType: AUDIOCLIENT_ACTIVATION_TYPE_PROCESS_LOOPBACK,
                Anonymous: AUDIOCLIENT_ACTIVATION_PARAMS_0 {
                    ProcessLoopbackParams: AUDIOCLIENT_PROCESS_LOOPBACK_PARAMS {
                        TargetProcessId: process_id,
                        ProcessLoopbackMode: if include_tree {
                            PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE
                        } else {
                            PROCESS_LOOPBACK_MODE_EXCLUDE_TARGET_PROCESS_TREE
                        },
                    },
                },
            },
            prop: PROPVARIANT::default(),
        });
        // Moving the box does not move its contents,
        // so the pointer stays valid as long as the box lives.
        let data = ptr::from_mut(&mut params.params).cast();
        params.prop = PROPVARIANT {
            Anonymous: tagPROPVARIANT_0 {
                Anonymous: ManuallyDrop::new(tagPROPVARIANT_0_0 {
                    vt: VT_BLOB,
                    wReserved1: 0,
                    wReserved2: 0,
                    wReserved3: 0,
                    Anonymous: tagPROPVARIANT_0_0_0 {
                        blob: BLOB {
                            cbSize: size_of::<AUDIOCLIENT_ACTIVATION_PARAMS>() as u32,
                            pBlobData: data,
                        },
                    },
                }),
            },
        };
        // SAFETY: the constant is a valid nul terminated string.
        let path = unsafe { VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK.to_hstring() };
        PendingActivation::new(
            Ok(path),
            Some(params),
            Direction::Render,
            Some(ShareMode::Shared),
        )
    }

    /// Creates an [AudioClient] on the default device of a direction,
    /// with [automatic stream routing](https://learn.microsoft.com/en-us/windows/win32/coreaudio/automatic-stream-routing).
    /// This needs Windows 10 version 1607 or later.
    ///
    /// A client made this way is not tied to one endpoint.
    /// When the default device changes, Windows moves the stream over to the new one.
    /// This differs from a client from [DeviceEnumerator::get_default_device]
    /// (that one is opened on the current default device,
    /// and its stream does __not__ move to another device if the default is changed).
    ///
    /// The client is activated with
    /// [ActivateAudioInterfaceAsync](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nf-mmdeviceapi-activateaudiointerfaceasync),
    /// using the `DEVINTERFACE_AUDIO_RENDER` or `DEVINTERFACE_AUDIO_CAPTURE` interface class as the device path.
    /// The thread that polls the [PendingActivation] must have COM initialised,
    /// see [windows_core::init_mta] and [windows_core::init_sta].
    ///
    /// The `direction` selects the default render or capture device,
    /// and is what [AudioClient::get_direction] reports until the client is initialised.
    /// A loopback capture of the default render device is set up by passing [Direction::Render] here,
    /// and then [Direction::Capture] to [AudioClient::initialize_client],
    /// as for a render device from the [DeviceCollection].
    ///
    /// The Microsoft documentation does not say which device role the stream follows,
    /// or what a running stream sees when it is moved to a device with a different mix format.
    ///
    /// # Exclusive mode
    /// Exclusive mode does not work on a client made this way.
    /// [AudioClient::is_supported] and [AudioClient::is_supported_exclusive_with_quirks]
    /// accept an exclusive mode format exactly as they would on the device itself,
    /// but [AudioClient::initialize_client] then fails with `E_INVALIDARG`,
    /// for both event driven and polled exclusive mode.
    /// This is not documented by Microsoft, and the error is passed through as it is.
    /// Use a [Device] from the [DeviceEnumerator] for exclusive mode.
    ///
    /// # Non-functional methods
    /// There is no [Device] behind a client made this way,
    /// so everything that needs one is unavailable.
    /// This includes the [CapabilityProbe](crate::CapabilityProbe),
    /// the [DataRange](crate::DataRange)s, the device state, and the endpoint properties.
    ///
    /// # Example
    /// Marked `no_run` because it needs a running audio service, which a build
    /// machine may not have. The behaviour is covered by the device backed tests.
    /// ```no_run
    /// use wasapi::{AudioClient, Direction, StreamMode};
    ///
    /// windows_core::init_mta().unwrap();
    /// let mut audio_client = AudioClient::new_default_device_client(Direction::Render).join().unwrap();
    /// let format = audio_client.get_mixformat().unwrap();
    /// let (default_period, _min_period) = audio_client.get_device_period().unwrap();
    /// let mode = StreamMode::EventsShared {
    ///     autoconvert: true,
    ///     buffer_duration_hns: default_period,
    /// };
    /// audio_client.initialize_client(&format, Direction::Render, mode, None).unwrap();
    /// ```
    pub fn new_default_device_client(direction: Direction) -> PendingActivation {
        let class = match direction {
            Direction::Render => DEVINTERFACE_AUDIO_RENDER,
            Direction::Capture => DEVINTERFACE_AUDIO_CAPTURE,
        };
        // PWSTR is a transparent wrapper around the `*mut u16` that StringFromIID writes.
        let path = out(|p: *mut PWSTR| unsafe { StringFromIID(&class, p.cast()) })
            .map_err(WasapiError::from)
            .and_then(take_pwstr)
            .map(HSTRING::from);
        PendingActivation::new(path, None, direction, None)
    }

    /// Creates an [AudioClient] on the device with the given device interface path.
    ///
    /// This is for devices found by some other means than the [DeviceCollection] of this crate,
    /// most commonly the WinRT `DeviceInformation` and `MediaDevice` classes.
    /// The `Id` of a `DeviceInformation` from `MediaDevice.GetAudioRenderSelector()` or
    /// `MediaDevice.GetAudioCaptureSelector()` is such a path,
    /// and so are the ids from `MediaDevice.GetDefaultAudioRenderId()` and
    /// `MediaDevice.GetDefaultAudioCaptureId()`.
    /// The client is activated with
    /// [ActivateAudioInterfaceAsync](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nf-mmdeviceapi-activateaudiointerfaceasync),
    /// and the returned [PendingActivation] handles the completion,
    /// so the caller needs no completion handler and no bindings for the activation.
    ///
    /// A path has the form `\\?\SWD#MMDEVAPI#{endpoint id}#{interface class}`,
    /// where the endpoint id is what [Device::get_id] returns for the same device,
    /// and the interface class is `DEVINTERFACE_AUDIO_RENDER` or `DEVINTERFACE_AUDIO_CAPTURE`.
    /// The bare endpoint id is __not__ a path,
    /// and activation fails with `ERROR_FILE_NOT_FOUND` if it is passed instead.
    ///
    /// The client is tied to that one endpoint.
    /// A path from `GetDefaultAudioRenderId()` names whichever device was the default at the time,
    /// and a stream on it does not follow later changes of the default.
    /// Use [AudioClient::new_default_device_client] for a stream that does.
    ///
    /// Exclusive mode works on a client made this way,
    /// unlike on one from [AudioClient::new_default_device_client].
    ///
    /// The `direction` is the direction of the endpoint, as for [AudioClient::from_raw].
    /// A loopback capture of a render device is set up by passing [Direction::Render] here,
    /// and then [Direction::Capture] to [AudioClient::initialize_client].
    ///
    /// The thread that polls the [PendingActivation] must have COM initialised,
    /// see [windows_core::init_mta] and [windows_core::init_sta].
    /// A thread that has not initialised COM is in the
    /// [implicit MTA](https://learn.microsoft.com/en-us/windows/win32/com/multithreaded-apartments)
    /// when some other thread of the process already has the MTA open,
    /// which is usually the case once the WinRT classes have been used,
    /// and then the activation works without initialising COM on that thread.
    ///
    /// A path containing a nul character is rejected with `E_INVALIDARG`,
    /// since it would otherwise be cut short at the nul.
    ///
    /// # Non-functional methods
    /// There is no [Device] behind a client made this way,
    /// so everything that needs one is unavailable.
    /// This includes the [CapabilityProbe](crate::CapabilityProbe),
    /// the [DataRange](crate::DataRange)s, the device state, and the endpoint properties.
    /// Use the WinRT APIs for those.
    ///
    /// # Example
    /// Marked `no_run` because it needs a running audio service, which a build
    /// machine may not have. The behaviour is covered by the device backed tests.
    /// ```no_run
    /// use wasapi::{AudioClient, Direction, StreamMode};
    ///
    /// windows_core::init_mta().unwrap();
    /// // From DeviceInformation.Id, for example.
    /// let path = r"\\?\SWD#MMDEVAPI#{0.0.0.00000000}.{f34f553a-b91d-4484-9455-960340b7cdcd}#{e6327cad-dcec-4949-ae8a-991e976a79d2}";
    /// let mut audio_client = AudioClient::from_device_path(path, Direction::Render).join().unwrap();
    /// let format = audio_client.get_mixformat().unwrap();
    /// let (default_period, _min_period) = audio_client.get_device_period().unwrap();
    /// let mode = StreamMode::EventsShared {
    ///     autoconvert: true,
    ///     buffer_duration_hns: default_period,
    /// };
    /// audio_client.initialize_client(&format, Direction::Render, mode, None).unwrap();
    /// ```
    pub fn from_device_path(
        device_interface_path: &str,
        direction: Direction,
    ) -> PendingActivation {
        let path = if device_interface_path.contains('\0') {
            Err(windows_core::Error::from(E_INVALIDARG).into())
        } else {
            Ok(HSTRING::from(device_interface_path))
        };
        PendingActivation::new(path, None, direction, None)
    }

    /// Build an [AudioClient] from a raw COM interface pointer to an audio client
    /// that has already been activated.
    ///
    /// This is for the cases where the device is found by some other means than the
    /// [DeviceCollection] of this crate,
    /// and the interface is activated by the caller.
    /// For a device path from the WinRT `MediaDevice` and `DeviceInformation` classes,
    /// [AudioClient::from_device_path] does the activation
    /// and is usually the simpler choice.
    /// This method is for interfaces activated in some other way,
    /// for example with activation parameters that this crate does not model.
    /// The streaming code of this crate works the same as for a client from
    /// [Device::get_iaudioclient].
    ///
    /// The pointer is borrowed. The [AudioClient] takes a reference of its own,
    /// so the caller keeps, and must still release, the reference it holds.
    /// The pointer may be to any interface of the object,
    /// the `IAudioClient` interface is looked up with `QueryInterface`,
    /// and an object that has none gives an `E_NOINTERFACE` error.
    /// A null pointer gives an `E_POINTER` error.
    ///
    /// The `direction` is the direction of the endpoint the client was activated from,
    /// not the direction of the stream.
    /// A loopback capture stream is set up by passing [Direction::Render] here,
    /// and then [Direction::Capture] to [AudioClient::initialize_client],
    /// exactly as for a render device from the [DeviceCollection].
    /// Getting this wrong makes [AudioClient::initialize_client] either
    /// return an error or silently set up the wrong kind of stream.
    ///
    /// The caller is responsible for COM being initialised on the thread,
    /// see [windows_core::init_mta] and [windows_core::init_sta].
    ///
    /// # Non-functional methods
    /// There is no [Device] behind a client made this way,
    /// so everything that needs one is unavailable.
    /// This includes the [CapabilityProbe](crate::CapabilityProbe),
    /// the [DataRange](crate::DataRange)s, the device state, and the endpoint properties.
    /// Use the WinRT APIs, or whatever provided the interface, for those.
    ///
    /// # Safety
    ///
    /// `ptr` must be null, or point to a live COM interface.
    ///
    /// [AudioClient] is `Send` and `Sync`, and so are the wrappers of the services that it
    /// hands out through `GetService`, so the object and its services must be
    /// [agile](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nn-objidl-iagileobject).
    /// The clients that Windows activates are.
    /// A client implemented by anyone else must be agile too.
    ///
    /// # Example
    /// Marked `no_run` because it needs a running audio service, which a build
    /// machine may not have.
    /// The device tests in `tests/device/activation.rs` show the activation itself,
    /// completion handler included.
    /// ```no_run
    /// use wasapi::{AudioClient, Direction, StreamMode};
    /// use windows_core::{IUnknown, Interface};
    ///
    /// # fn activate_somehow() -> IUnknown { unimplemented!() }
    /// windows_core::init_mta().unwrap();
    /// // Activate the interface in some other way, for example through
    /// // ActivateAudioInterfaceAsync with a device path from WinRT.
    /// // The bindings that did it hand back an interface that owns its reference.
    /// let interface = activate_somehow();
    ///
    /// let mut audio_client =
    ///     unsafe { AudioClient::from_raw(interface.as_raw(), Direction::Render) }.unwrap();
    /// // The wrapper holds its own reference, so the caller's one can be released.
    /// drop(interface);
    /// let format = audio_client.get_mixformat().unwrap();
    /// let (default_period, _min_period) = audio_client.get_device_period().unwrap();
    /// let mode = StreamMode::EventsShared {
    ///     autoconvert: true,
    ///     buffer_duration_hns: default_period,
    /// };
    /// audio_client.initialize_client(&format, Direction::Render, mode, None).unwrap();
    /// ```
    pub unsafe fn from_raw(ptr: *mut c_void, direction: Direction) -> WasapiRes<Self> {
        let client: IAudioClient = unsafe { cast_raw(ptr)? };
        Ok(AudioClient {
            client,
            direction,
            sharemode: None,
            timingmode: None,
            bytes_per_frame: None,
            origin: None,
            properties: None,
        })
    }

    /// Returns the raw `IAudioClient` interface pointer of this [AudioClient],
    /// for reaching the parts of the interface that this crate does not wrap,
    /// and the newer interface versions through `QueryInterface`.
    ///
    /// The pointer is borrowed, and stays valid as long as the [AudioClient] does,
    /// or until [AudioClient::initialize_client] replaces the client, see its buffer alignment section.
    /// To keep the interface for longer, take a reference of its own,
    /// for example with `IAudioClient::from_raw_borrowed(&ptr).cloned()` in the `windows` crate.
    ///
    /// An [AudioClient] caches the direction, the sharing mode, the timing mode and
    /// the frame size that [AudioClient::initialize_client] was called with,
    /// and the rest of the crate trusts that cache.
    /// Calling the interface directly goes behind it,
    /// and nothing detects or reports the divergence.
    ///
    /// __Never__ call `Initialize` on this interface.
    /// Always set the stream up with [AudioClient::initialize_client],
    /// and use this interface only for what the crate does not cover.
    /// Initialising it directly leaves the frame size unset,
    /// which makes [AudioCaptureClient::read_from_device] panic and
    /// [AudioRenderClient::write_to_device] play noise without reporting an error.
    pub fn as_raw(&self) -> *mut c_void {
        self.client.as_raw()
    }

    /// Get MixFormat of the device. This is the format the device uses in shared mode and should always be accepted.
    pub fn get_mixformat(&self) -> WasapiRes<WaveFormat> {
        let mut format_ptr = ptr::null_mut();
        unsafe { self.client.GetMixFormat(&mut format_ptr).ok()? };
        let parse_result = unsafe { WaveFormat::parse(format_ptr.cast()) };
        unsafe { CoTaskMemFree(format_ptr.cast()) };
        parse_result
    }

    /// Check if a format is supported.
    /// If it's directly supported, this returns Ok(None). If not, but a similar format is, then the nearest matching supported format is returned as Ok(Some(WaveFormat)).
    ///
    /// NOTE: For exclusive mode, this function may not always give the right result for 1- and 2-channel formats.
    /// From the [Microsoft documentation](https://docs.microsoft.com/en-us/windows/win32/coreaudio/device-formats#specifying-the-device-format):
    /// > For exclusive-mode formats, the method queries the device driver.
    /// > Some device drivers will report that they support a 1-channel or 2-channel PCM format if the format is specified by a stand-alone WAVEFORMATEX structure,
    /// > but will reject the same format if it is specified by a WAVEFORMATEXTENSIBLE structure.
    /// > To obtain reliable results from these drivers, exclusive-mode applications should call IsFormatSupported twice for each 1-channel or 2-channel PCM format.
    /// > One call should use a stand-alone WAVEFORMATEX structure to specify the format, and the other call should use a WAVEFORMATEXTENSIBLE structure to specify the same format.
    ///
    /// If the first call fails, use [WaveFormat::to_waveformatex] to get a copy of the WaveFormat in the simpler WAVEFORMATEX representation.
    /// Then call this function again with the new WafeFormat structure.
    /// If the driver then reports that the format is supported, use the original WaveFormat structure when calling [AudioClient::initialize_client].
    ///
    /// Note that [WaveFormat::to_waveformatex] returns an error for formats that a WAVEFORMATEX cannot describe without ambiguity.
    /// A 24 bit format must never be queried as WAVEFORMATEX, since a driver may then accept it and treat it as 24 bit padded in 32 bit containers.
    ///
    /// See also the helper function [is_supported_exclusive_with_quirks](AudioClient::is_supported_exclusive_with_quirks).
    pub fn is_supported(
        &self,
        wave_fmt: &WaveFormat,
        sharemode: ShareMode,
    ) -> WasapiRes<Option<WaveFormat>> {
        let supported = match sharemode {
            ShareMode::Exclusive => {
                unsafe {
                    self.client
                        .IsFormatSupported(
                            AUDCLNT_SHAREMODE_EXCLUSIVE,
                            wave_fmt.as_waveformatex_ref(),
                            None,
                        )
                        .ok()?
                };
                None
            }
            ShareMode::Shared => {
                let mut supported_format: *mut WAVEFORMATEX = std::ptr::null_mut();
                unsafe {
                    self.client
                        .IsFormatSupported(
                            AUDCLNT_SHAREMODE_SHARED,
                            wave_fmt.as_waveformatex_ref(),
                            Some(&mut supported_format),
                        )
                        .ok()?
                };
                // Check if we got a pointer to a WAVEFORMATEX structure.
                if supported_format.is_null() {
                    // The pointer is still null, thus the format is supported as is.
                    debug!("The requested format is supported");
                    None
                } else {
                    debug!("The requested format is not supported but a simular one is");
                    let parse_result = unsafe { WaveFormat::parse(supported_format.cast()) };
                    unsafe { CoTaskMemFree(supported_format.cast()) };
                    Some(parse_result?)
                }
            }
        };
        Ok(supported)
    }

    /// A helper function for checking if a format is supported.
    /// It calls `is_supported` several times with different options
    /// in order to find a format that the device accepts.
    ///
    /// The alternatives it tries are:
    /// - The format as given.
    /// - If one or two channels, try with the format as WAVEFORMATEX.
    ///   This is skipped for formats that a WAVEFORMATEX cannot describe without ambiguity,
    ///   such as 24 bit samples, see [WaveFormat::to_waveformatex].
    /// - Try with different channel masks, see [make_channelmasks]:
    ///   - If channels <= 8: Recommended mask(s) from ksmedia.h.
    ///   - If channels <= 18: Simple mask.
    ///   - Zero mask, which assigns no speaker positions.
    ///     Few devices accept it, but for some it is the only one that works.
    ///
    /// If an accepted format is found, this is returned.
    /// The returned format carries the mask that was accepted, which may differ
    /// from the one that was asked for.
    /// An error means no accepted format was found.
    pub fn is_supported_exclusive_with_quirks(
        &self,
        wave_fmt: &WaveFormat,
    ) -> WasapiRes<WaveFormat> {
        let mut wave_fmt = wave_fmt.clone();
        let supported_direct = self.is_supported(&wave_fmt, ShareMode::Exclusive);
        if supported_direct.is_ok() {
            debug!("The requested format is supported as provided");
            return Ok(wave_fmt);
        }
        if wave_fmt.get_nchannels() <= 2 {
            // The WAVEFORMATEX representation is only tried for formats where it is unambiguous,
            // see the note on WaveFormat::to_waveformatex.
            match wave_fmt.to_waveformatex() {
                Ok(wave_formatex) => {
                    debug!("Repeating query with format as WAVEFORMATEX");
                    if self
                        .is_supported(&wave_formatex, ShareMode::Exclusive)
                        .is_ok()
                    {
                        debug!("The requested format is supported as WAVEFORMATEX");
                        return Ok(wave_formatex);
                    }
                }
                Err(err) => {
                    debug!("Skipping query with format as WAVEFORMATEX, {err}");
                }
            }
        }
        let masks = make_channelmasks(wave_fmt.get_nchannels() as usize);
        for mask in masks {
            debug!("Repeating query with channel mask: {mask:#010b}");
            wave_fmt.wave_fmt.dwChannelMask = mask;
            if self.is_supported(&wave_fmt, ShareMode::Exclusive).is_ok() {
                debug!("The requested format is supported with a modified mask: {mask:#010b}");
                return Ok(wave_fmt);
            }
        }
        Err(WasapiError::UnsupportedFormat)
    }

    /// Get default and minimum periods in 100-nanosecond units
    pub fn get_device_period(&self) -> WasapiRes<(i64, i64)> {
        let mut def_time: i64 = 0;
        let mut min_time: i64 = 0;
        unsafe {
            self.client
                .GetDevicePeriod(Some(&mut def_time), Some(&mut min_time))
                .ok()?
        };
        trace!("default period {def_time}, min period {min_time}");
        Ok((def_time, min_time))
    }

    /// Helper function for calculating a period size in 100-nanosecond units that is near a desired value,
    /// and always larger than the minimum value supported by the device.
    /// The returned value leads to a device buffer size that is aligned both to the frame size of the format,
    /// and the optional align_bytes value.
    /// This parameter is used for devices that require the buffer size to be a multiple of a certain number of bytes.
    /// Give None, Some(0) or Some(1) if the device has no special requirements for the alignment.
    /// For example, all devices following the Intel High Definition Audio specification require buffer sizes in multiples of 128 bytes.
    ///
    /// See also the `playnoise_exclusive` example.
    pub fn calculate_aligned_period_near(
        &self,
        desired_period: i64,
        align_bytes: Option<u32>,
        wave_fmt: &WaveFormat,
    ) -> WasapiRes<i64> {
        let (_default_period, min_period) = self.get_device_period()?;
        let adjusted_desired_period = cmp::max(desired_period, min_period);
        let frame_bytes = wave_fmt.get_blockalign();
        let period_alignment_bytes = match align_bytes {
            Some(0) => frame_bytes,
            Some(bytes) => frame_bytes.lcm(&bytes),
            None => frame_bytes,
        };
        let period_alignment_frames = period_alignment_bytes as i64 / frame_bytes as i64;
        let desired_period_frames =
            (adjusted_desired_period as f64 * wave_fmt.get_samplespersec() as f64 / 10000000.0)
                .round() as i64;
        let min_period_frames =
            (min_period as f64 * wave_fmt.get_samplespersec() as f64 / 10000000.0).ceil() as i64;
        let mut nbr_segments = desired_period_frames / period_alignment_frames;
        if nbr_segments * period_alignment_frames < min_period_frames {
            // Add one segment if the value got rounded down below the minimum
            nbr_segments += 1;
        }
        let aligned_period = calculate_period_100ns(
            period_alignment_frames * nbr_segments,
            wave_fmt.get_samplespersec() as i64,
        );
        Ok(aligned_period)
    }

    /// Initialize an [AudioClient] for the given direction, sharemode, timing mode and format.
    /// This method wraps [IAudioClient::Initialize()](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-initialize).
    ///
    /// ### Sharing mode
    /// In WASAPI, sharing mode determines how multiple audio applications interact with the same audio endpoint.
    /// There are two primary sharing modes: Shared and Exclusive.
    /// #### Shared Mode ([ShareMode::Shared])
    /// - Multiple applications can simultaneously access the audio device.
    /// - The system's audio engine mixes the audio streams from all applications.
    /// - The application has no control over the sample rate and format used by the device.
    /// - The audio engine can perform automatic sample rate and format conversion,
    ///   meaning that almost any format can be accepted.
    ///
    /// #### Exclusive Mode ([ShareMode::Exclusive])
    /// - Only one application can access the audio device at a time.
    /// - This mode provides lower latency but requires the device to support the exact audio format requested.
    /// - The application can control the sample rate and format used by the device.
    ///
    /// ### Timing mode
    /// Event-driven mode and polling mode are two different ways of handling audio buffer updates.
    ///
    /// #### Event-Driven Mode ([TimingMode::Events])
    ///   - In this mode, the application registers an event handle using [AudioClient::set_get_eventhandle()].
    ///   - The system signals this event whenever a new buffer of audio data is ready to be processed (either for rendering or capture).
    ///   - The application's audio processing thread waits on this event ([Handle::wait_for_event()]).
    ///   - When the event is signaled, the thread wakes up to processes the available data, and then goes back to waiting.
    ///   - This mode is generally more efficient because the application only wakes up when there's work to do.
    ///   - It's suitable for real-time audio applications where low latency is important.
    ///   - This mode is not supported by all devices in exclusive mode (but all devices are supported in shared mode).
    ///   - In exclusive mode, devices using the standard Windows USB audio driver can have issues
    ///     with stuttering sound on playback.
    ///
    /// #### Polling Mode ([TimingMode::Polling])
    ///   - In this mode, the application periodically calls [AudioClient::get_current_padding()] (for capture)
    ///     or [AudioClient::get_available_space_in_frames()] (for playback)
    ///     to check how much data is available or required.
    ///   - The thread processes the data, and then goes to sleep, for example by calling [std::thread::sleep()].
    ///   - This mode is less efficient and is more prone to glitches when running at low latency.
    ///   - In exclusive mode, it supports more devices, and does not have the stuttering issue with USB audio devices.
    ///
    /// ### Audio session
    /// `session_guid` is the `AudioSessionGuid` parameter of
    /// [IAudioClient::Initialize()](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-initialize).
    /// `None` puts the stream in the default session of the process, which is what most callers want.
    /// Streams of one process that are initialized with the same GUID on the same endpoint
    /// share one session, and the volume mixer shows one entry per session.
    /// Giving each stream its own GUID gives each stream its own entry,
    /// for instance to name them separately with [AudioSessionControl::set_display_name].
    /// `Some(GUID::zeroed())` is the same as `None`.
    /// See [Audio Sessions](https://learn.microsoft.com/en-us/windows/win32/coreaudio/audio-sessions).
    ///
    /// ### Buffer alignment in exclusive event mode
    /// With [StreamMode::EventsExclusive], an `AUDCLNT_E_BUFFER_SIZE_NOT_ALIGNED` error is handled
    /// as described in the [remarks of IAudioClient::Initialize()](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-initialize#remarks),
    /// by initializing a new client on the same endpoint with the aligned period.
    /// The period can then differ from the requested one, and [AudioClient::get_buffer_size] gives the one the client got.
    /// The new client replaces the old one, so a pointer from [AudioClient::as_raw] taken before this call is no longer valid.
    /// A client from [AudioClient::from_raw] can't be activated again, and returns the error as it is.
    /// If the retry fails, its error is returned instead.
    ///
    /// # Example
    /// Marked `no_run` because it needs a running audio service, which a build
    /// machine may not have. The behaviour is covered by the device backed tests.
    /// ```no_run
    /// use wasapi::{DeviceEnumerator, Direction, GUID, StreamMode};
    ///
    /// windows_core::init_mta().unwrap();
    /// let device = DeviceEnumerator::new()?.get_default_device(Direction::Render)?;
    /// let mut client = device.get_iaudioclient()?;
    /// let format = client.get_mixformat()?;
    /// let (default_period, _) = client.get_device_period()?;
    /// let mode = StreamMode::EventsShared {
    ///     autoconvert: false,
    ///     buffer_duration_hns: default_period,
    /// };
    /// // Any GUID that is stable for this stream, for example a fixed one per stream role.
    /// let session = GUID::from_u128(0x6d3f_2a71_0c4e_4b8a_9f15_83e2_7a0b_c4d1);
    /// client.initialize_client(&format, Direction::Render, mode, Some(session))?;
    /// client
    ///     .get_audiosessioncontrol()?
    ///     .set_display_name("Notifications")?;
    /// # Ok::<(), wasapi::WasapiError>(())
    /// ```
    pub fn initialize_client(
        &mut self,
        wavefmt: &WaveFormat,
        direction: Direction,
        stream_mode: StreamMode,
        session_guid: Option<GUID>,
    ) -> WasapiRes<()> {
        let sharemode = match stream_mode {
            StreamMode::PollingShared { .. } | StreamMode::EventsShared { .. } => ShareMode::Shared,
            StreamMode::PollingExclusive { .. } | StreamMode::EventsExclusive { .. } => {
                ShareMode::Exclusive
            }
        };
        let timing = match stream_mode {
            StreamMode::PollingShared { .. } | StreamMode::PollingExclusive { .. } => {
                TimingMode::Polling
            }
            StreamMode::EventsShared { .. } | StreamMode::EventsExclusive { .. } => {
                TimingMode::Events
            }
        };
        let mut streamflags = match (self.direction, direction, sharemode) {
            (Direction::Render, Direction::Capture, ShareMode::Shared) => {
                AUDCLNT_STREAMFLAGS_LOOPBACK
            }
            (Direction::Render, Direction::Capture, ShareMode::Exclusive) => {
                return Err(WasapiError::LoopbackWithExclusiveMode);
            }
            (Direction::Capture, Direction::Render, _) => {
                return Err(WasapiError::RenderToCaptureDevice);
            }
            _ => 0,
        };
        if matches!(
            stream_mode,
            StreamMode::PollingShared {
                autoconvert: true,
                ..
            } | StreamMode::EventsShared {
                autoconvert: true,
                ..
            }
        ) {
            streamflags |=
                AUDCLNT_STREAMFLAGS_AUTOCONVERTPCM | AUDCLNT_STREAMFLAGS_SRC_DEFAULT_QUALITY;
        }
        if timing == TimingMode::Events {
            streamflags |= AUDCLNT_STREAMFLAGS_EVENTCALLBACK;
        }
        let mode = match sharemode {
            ShareMode::Exclusive => AUDCLNT_SHAREMODE_EXCLUSIVE,
            ShareMode::Shared => AUDCLNT_SHAREMODE_SHARED,
        };
        let (period, buffer_duration) = match stream_mode {
            StreamMode::PollingShared {
                buffer_duration_hns,
                ..
            } => (0, buffer_duration_hns),
            StreamMode::EventsShared {
                buffer_duration_hns,
                ..
            } => (0, buffer_duration_hns),
            StreamMode::PollingExclusive {
                period_hns,
                buffer_duration_hns,
            } => (period_hns, buffer_duration_hns),
            StreamMode::EventsExclusive { period_hns, .. } => (period_hns, period_hns),
        };
        let initialize = |client: &IAudioClient, buffer_duration: i64, period: i64| unsafe {
            client
                .Initialize(
                    mode,
                    streamflags,
                    buffer_duration,
                    period,
                    wavefmt.as_waveformatex_ref(),
                    session_guid.as_ref().map(|guid| guid as *const GUID),
                )
                .ok()
        };
        let mut result = initialize(&self.client, buffer_duration, period);
        let not_aligned = matches!(stream_mode, StreamMode::EventsExclusive { .. })
            && result
                .as_ref()
                .is_err_and(|err| err.code() == AUDCLNT_E_BUFFER_SIZE_NOT_ALIGNED);
        if let (true, Some(origin)) = (not_aligned, &self.origin) {
            let frames = self.get_buffer_size()?;
            let aligned = calculate_period_100ns(frames as i64, wavefmt.get_samplespersec() as i64);
            debug!("buffer size not aligned, retrying with {frames} frames");
            // The Microsoft docs release the failed client before activating the new one.
            // Releasing it after keeps a client in self.client if the activation fails.
            self.client = origin.activate(self.direction)?;
            if let Some(properties) = &self.properties {
                apply_properties(&self.client, properties)?;
            }
            result = initialize(&self.client, aligned, aligned);
        }
        result?;
        self.direction = direction;
        self.sharemode = Some(sharemode);
        self.timingmode = Some(timing);
        self.bytes_per_frame = Some(wavefmt.get_blockalign() as usize);
        Ok(())
    }

    /// Create and return an event handle for an [AudioClient].
    /// This is required when using an [AudioClient] initialized for event driven mode, [TimingMode::Events].
    pub fn set_get_eventhandle(&self) -> WasapiRes<Handle> {
        let h_event = unsafe { CreateEventA(None, false, false, PCSTR::null()) };
        if h_event.is_null() {
            return Err(windows_core::Error::from_thread().into());
        }
        // Wrapped before SetEventHandle, so that the event is closed if that fails.
        let handle = Handle { handle: h_event };
        unsafe { self.client.SetEventHandle(handle.handle).ok()? };
        Ok(handle)
    }

    /// Get buffer size in frames,
    /// see [IAudioClient::GetBufferSize](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-getbuffersize).
    pub fn get_buffer_size(&self) -> WasapiRes<u32> {
        let buffer_frame_count = out(|p| unsafe { self.client.GetBufferSize(p) })?;
        trace!("buffer_frame_count {buffer_frame_count}");
        Ok(buffer_frame_count)
    }

    /// Get current padding in frames.
    /// This represents the number of frames currently in the buffer, for both capture and render devices.
    /// The exact meaning depends on how the AudioClient was initialized, see
    /// [IAudioClient::GetCurrentPadding](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-getcurrentpadding).
    pub fn get_current_padding(&self) -> WasapiRes<u32> {
        let padding_count = out(|p| unsafe { self.client.GetCurrentPadding(p) })?;
        trace!("padding_count {padding_count}");
        Ok(padding_count)
    }

    /// Get buffer size minus padding in frames.
    /// Use this to find out how much free space is available in the buffer.
    pub fn get_available_space_in_frames(&self) -> WasapiRes<u32> {
        let frames = match (self.sharemode, self.timingmode) {
            (Some(ShareMode::Exclusive), Some(TimingMode::Events)) => {
                let buffer_frame_count = out(|p| unsafe { self.client.GetBufferSize(p) })?;
                trace!("buffer_frame_count {buffer_frame_count}");
                buffer_frame_count
            }
            (Some(_), Some(_)) => {
                let padding_count = out(|p| unsafe { self.client.GetCurrentPadding(p) })?;
                let buffer_frame_count = out(|p| unsafe { self.client.GetBufferSize(p) })?;

                buffer_frame_count - padding_count
            }
            _ => return Err(WasapiError::ClientNotInit),
        };
        Ok(frames)
    }

    /// Start the stream on an `IAudioClient`
    ///
    /// For playback, fill the buffer with data before starting the stream,
    /// see [Rendering a Stream](https://learn.microsoft.com/en-us/windows/win32/coreaudio/rendering-a-stream).
    /// Use [AudioClient::get_available_space_in_frames()] to get the number of frames to write.
    /// When using [TimingMode::Events], the event should then be waited for
    /// at the start of the playback loop, before writing more data.
    pub fn start_stream(&self) -> WasapiRes<()> {
        unsafe { self.client.Start().ok()? };
        Ok(())
    }

    /// Stop the stream on an `IAudioClient`
    pub fn stop_stream(&self) -> WasapiRes<()> {
        unsafe { self.client.Stop().ok()? };
        Ok(())
    }

    /// Reset the stream on an `IAudioClient`
    pub fn reset_stream(&self) -> WasapiRes<()> {
        unsafe { self.client.Reset().ok()? };
        Ok(())
    }

    /// Get a rendering (playback) client
    pub fn get_audiorenderclient(&self) -> WasapiRes<AudioRenderClient> {
        let client = unsafe { self.client.GetService::<IAudioRenderClient>()? };
        Ok(AudioRenderClient {
            client,
            bytes_per_frame: self.bytes_per_frame.unwrap_or_default(),
        })
    }

    /// Get a capture client
    pub fn get_audiocaptureclient(&self) -> WasapiRes<AudioCaptureClient> {
        let client = unsafe { self.client.GetService::<IAudioCaptureClient>()? };
        Ok(AudioCaptureClient {
            client,
            sharemode: self.sharemode,
            bytes_per_frame: self.bytes_per_frame.unwrap_or_default(),
        })
    }

    /// Get the [AudioSessionControl]
    pub fn get_audiosessioncontrol(&self) -> WasapiRes<AudioSessionControl> {
        let control = unsafe { self.client.GetService::<IAudioSessionControl>()? };
        Ok(AudioSessionControl { control })
    }

    /// Get the [AudioClock]
    pub fn get_audioclock(&self) -> WasapiRes<AudioClock> {
        let clock = unsafe { self.client.GetService::<IAudioClock>()? };
        Ok(AudioClock { clock })
    }

    /// Get the direction for this [AudioClient]
    pub fn get_direction(&self) -> Direction {
        self.direction
    }

    /// Get the sharemode for this [AudioClient].
    /// The sharemode is decided when the client is initialized.
    pub fn get_sharemode(&self) -> Option<ShareMode> {
        self.sharemode
    }

    /// Get the timing mode for this [AudioClient].
    /// The mode is decided when the client is initialized.
    pub fn get_timing_mode(&self) -> Option<TimingMode> {
        self.timingmode
    }

    /// Get the Acoustic Echo Cancellation Control.
    /// If it succeeds, the capture endpoint supports control of the loopback reference endpoint for AEC.
    pub fn get_aec_control(&self) -> WasapiRes<AcousticEchoCancellationControl> {
        let control = unsafe {
            self.client
                .GetService::<IAcousticEchoCancellationControl>()?
        };
        Ok(AcousticEchoCancellationControl { control })
    }

    /// Get the Audio Effects Manager.
    pub fn get_audio_effects_manager(&self) -> WasapiRes<AudioEffectsManager> {
        let manager = unsafe { self.client.GetService::<IAudioEffectsManager>()? };
        Ok(AudioEffectsManager { manager })
    }

    /// Set properties of the client's audio stream.
    pub fn set_properties(&mut self, properties: AudioClientProperties) -> WasapiRes<()> {
        apply_properties(&self.client, &properties)?;
        self.properties = Some(properties);
        Ok(())
    }

    /// Check if the Acoustic Echo Cancellation (AEC) is supported.
    pub fn is_aec_supported(&self) -> WasapiRes<bool> {
        if !self.is_aec_effect_present()? {
            return Ok(false);
        }

        match unsafe { self.client.GetService::<IAcousticEchoCancellationControl>() } {
            Ok(_) => Ok(true),
            Err(err) if err == E_NOINTERFACE.into() => Ok(false),
            Err(err) => Err(err.into()),
        }
    }

    /// Check if the Acoustic Echo Cancellation (AEC) effect is currently present.
    fn is_aec_effect_present(&self) -> WasapiRes<bool> {
        // IAudioEffectsManager requires Windows 11 (build 22000 or higher).
        let audio_effects_manager = match self.get_audio_effects_manager() {
            Ok(manager) => manager,
            Err(WasapiError::Windows(win_err)) if win_err == E_NOINTERFACE.into() => {
                // Audio effects manager is not supported, so clearly not present.
                return Ok(false);
            }
            Err(err) => return Err(err),
        };

        if let Some(audio_effects) = audio_effects_manager.get_audio_effects()? {
            // Check if the AEC effect is present in the list of audio effects.
            let is_present = audio_effects
                .iter()
                .any(|effect| effect.id == AUDIO_EFFECT_TYPE_ACOUSTIC_ECHO_CANCELLATION);
            return Ok(is_present);
        }

        Ok(false)
    }

    /// The buffer size limits of the hardware audio engine, in 100-nanosecond units. Only available on endpoints
    /// that support hardware offloaded streams. Other endpoints will fail with `AUDCLNT_E_OFFLOAD_MODE_ONLY`.
    /// Use [AudioClient::is_offload_capable] to check beforehand.
    ///
    /// This function does not require the [AudioClient] to be initialized.
    ///
    /// WASAPI docs: [IAudioClient2::GetBufferSizeLimits](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient2-getbuffersizelimits)
    pub fn get_buffer_size_limits(
        &self,
        wavefmt: &WaveFormat,
        timing_mode: TimingMode,
    ) -> WasapiRes<(i64, i64)> {
        let audio_client_2 = self.client.cast::<IAudioClient2>()?;

        let mut min: i64 = 0;
        let mut max: i64 = 0;
        unsafe {
            audio_client_2
                .GetBufferSizeLimits(
                    wavefmt.as_waveformatex_ref(),
                    timing_mode == TimingMode::Events,
                    &mut min,
                    &mut max,
                )
                .ok()?;
        }

        Ok((min, max))
    }

    /// Whether or not this endpoint supports hardware offloaded audio stream.
    ///
    /// WASAPI docs: [IAudioClient2::IsOffloadCapable](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient2-isoffloadcapable)
    pub fn is_offload_capable(&self, category: StreamCategory) -> WasapiRes<bool> {
        let audio_client_2 = self.client.cast::<IAudioClient2>()?;

        let res = out(|p| unsafe { audio_client_2.IsOffloadCapable(category.to_raw(), p) })?;
        Ok(res.as_bool())
    }

    /// The shared mode engine's current format and period in frames.
    ///
    /// WASAPI docs: [IAudioClient3::GetCurrentSharedModeEnginePeriod](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient3-getcurrentsharedmodeengineperiod)
    pub fn get_current_shared_mode_engine_period(&self) -> WasapiRes<(WaveFormat, u32)> {
        let audio_client_3 = self.client.cast::<IAudioClient3>()?;

        let mut format_ptr = ptr::null_mut();
        let mut period = 0;
        unsafe {
            audio_client_3
                .GetCurrentSharedModeEnginePeriod(&mut format_ptr, &mut period)
                .ok()?;
        }
        let parse_result = unsafe { WaveFormat::parse(format_ptr.cast()) };
        unsafe {
            CoTaskMemFree(format_ptr.cast());
        }
        Ok((parse_result?, period))
    }

    /// The range of periods (in frames) which the shared mode engine supports for the given format.
    ///
    /// WASAPI docs: [IAudioClient3::GetSharedModeEnginePeriod](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient3-getsharedmodeengineperiod)
    pub fn get_shared_mode_engine_period(
        &self,
        wavefmt: &WaveFormat,
    ) -> WasapiRes<SharedModeEnginePeriod> {
        let audio_client_3 = self.client.cast::<IAudioClient3>()?;

        let mut values = SharedModeEnginePeriod {
            default: 0,
            fundamental: 0,
            min: 0,
            max: 0,
        };

        unsafe {
            audio_client_3
                .GetSharedModeEnginePeriod(
                    wavefmt.as_waveformatex_ref(),
                    &mut values.default,
                    &mut values.fundamental,
                    &mut values.min,
                    &mut values.max,
                )
                .ok()?;
        }

        Ok(values)
    }

    /// Initialize an [AudioClient] for a shared mode stream with the given periodicity.
    ///
    /// Take `period_in_frames` from [AudioClient::get_shared_mode_engine_period].
    /// Unlike [AudioClient::initialize_client], loopback capture and automatic format conversion
    /// are not available here.
    ///
    /// WASAPI docs: [IAudioClient3::InitializeSharedAudioStream](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient3-initializesharedaudiostream)
    pub fn initialize_shared_audio_stream(
        &mut self,
        wavefmt: &WaveFormat,
        timing_mode: TimingMode,
        period_in_frames: u32,
    ) -> WasapiRes<()> {
        let audio_client_3 = self.client.cast::<IAudioClient3>()?;

        let flags = match timing_mode {
            TimingMode::Events => AUDCLNT_STREAMFLAGS_EVENTCALLBACK,
            TimingMode::Polling => 0,
        };

        unsafe {
            audio_client_3
                .InitializeSharedAudioStream(
                    flags,
                    period_in_frames,
                    wavefmt.as_waveformatex_ref(),
                    None,
                )
                .ok()?;
        }

        self.sharemode = Some(ShareMode::Shared);
        self.timingmode = Some(timing_mode);
        self.bytes_per_frame = Some(wavefmt.get_blockalign() as usize);

        Ok(())
    }

    /// The maximum latency of the current stream, in 100-nanosecond units.
    /// Requires this [AudioClient] to be initialized.
    ///
    /// WASAPI docs: [IAudioClient::GetStreamLatency](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudioclient-getstreamlatency)
    pub fn get_stream_latency(&self) -> WasapiRes<i64> {
        let latency = out(|p| unsafe { self.client.GetStreamLatency(p) })?;
        Ok(latency)
    }
}

/// The values reported by [AudioClient::get_shared_mode_engine_period].
#[derive(Copy, Clone, Debug, PartialEq, Eq, Hash)]
pub struct SharedModeEnginePeriod {
    /// The default period, in frames.
    pub default: u32,
    /// The fundamental period, in frames.<br>
    /// The engine periodicity must always be an integral multiple of this value.
    pub fundamental: u32,
    /// The minimum period, in frames.
    pub min: u32,
    /// The maximum period, in frames.
    pub max: u32,
}

/// A builder for constructing parameters that describe the properties of the client's audio stream.
///
/// Wrapper for
/// [AudioClientProperties](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/ns-audioclient-audioclientproperties-r1).
#[derive(Copy, Clone, Debug)]
pub struct AudioClientProperties(RawClientProperties);

impl AudioClientProperties {
    /// Create a new [AudioClientProperties] struct with default values.
    pub fn new() -> Self {
        Self(RawClientProperties {
            cbSize: size_of::<RawClientProperties>() as u32,
            bIsOffload: windows_core::BOOL(FALSE),
            eCategory: AudioCategory_Other,
            Options: AUDCLNT_STREAMOPTIONS_NONE,
        })
    }

    /// Set whether or not the audio stream is hardware-offloaded.
    pub fn set_offload(mut self, is_offload: bool) -> Self {
        self.0.bIsOffload = is_offload.into();
        self
    }

    /// Specify the category of the audio stream.
    ///
    /// See [StreamCategory] for the possible categories.
    pub fn set_category(mut self, category: StreamCategory) -> Self {
        self.0.eCategory = category.to_raw();
        self
    }

    /// Set an option for the audio stream.
    /// Options accumulate, each call adds one.
    ///
    /// See [StreamOption] for the possible options.
    pub fn set_option(mut self, option: StreamOption) -> Self {
        self.0.Options |= option.to_raw();
        self
    }
}

impl Default for AudioClientProperties {
    fn default() -> Self {
        Self::new()
    }
}

/// Struct wrapping an [IAudioSessionManager](https://learn.microsoft.com/en-us/windows/win32/api/audiopolicy/nn-audiopolicy-iaudiosessionmanager)
#[derive(Debug)]
pub struct AudioSessionManager {
    session_manager: IAudioSessionManager,
}

impl AudioSessionManager {
    /// Get the `IAudioSessionEnumerator`
    pub fn get_audiosessionenumerator(&self) -> WasapiRes<AudioSessionEnumerator> {
        let session_manager2: IAudioSessionManager2 = self.session_manager.cast()?;
        let session_enumerator = unsafe { session_manager2.GetSessionEnumerator()? };

        Ok(AudioSessionEnumerator { session_enumerator })
    }
}

/// Struct wrapping an [IAudioSessionEnumerator](https://learn.microsoft.com/en-us/windows/win32/api/audiopolicy/nn-audiopolicy-iaudiosessionenumerator)
#[derive(Debug)]
pub struct AudioSessionEnumerator {
    session_enumerator: IAudioSessionEnumerator,
}

impl AudioSessionEnumerator {
    /// Get the count of sessions.
    pub fn get_count(&self) -> WasapiRes<i32> {
        Ok(out(|p| unsafe { self.session_enumerator.GetCount(p) })?)
    }

    /// Get the `IAudioSessionControl` at the specified index.
    pub fn get_session(&self, index: i32) -> WasapiRes<AudioSessionControl> {
        let session = out_interface(|p| unsafe { self.session_enumerator.GetSession(index, p) })?;

        Ok(AudioSessionControl { control: session })
    }
}

/// Iterator for [AudioSessionEnumerator]
///
/// The number of sessions is read once, when the iterator is created.
/// If reading it fails, the iterator yields that error as its only item.
#[derive(Debug)]
pub struct AudioSessionEnumeratorIter<'a> {
    enumerator: &'a AudioSessionEnumerator,
    index: i32,
    count: i32,
    error: Option<WasapiError>,
}

impl Iterator for AudioSessionEnumeratorIter<'_> {
    type Item = WasapiRes<AudioSessionControl>;

    fn next(&mut self) -> Option<Self::Item> {
        if let Some(err) = self.error.take() {
            return Some(Err(err));
        }
        if self.index < self.count {
            let session = self.enumerator.get_session(self.index);
            self.index += 1;
            Some(session)
        } else {
            None
        }
    }

    fn size_hint(&self) -> (usize, Option<usize>) {
        let remaining = (self.count - self.index) as usize + usize::from(self.error.is_some());
        (remaining, Some(remaining))
    }
}

impl ExactSizeIterator for AudioSessionEnumeratorIter<'_> {}

impl FusedIterator for AudioSessionEnumeratorIter<'_> {}

/// Implement iterator for [AudioSessionEnumerator]
impl<'a> IntoIterator for &'a AudioSessionEnumerator {
    type Item = WasapiRes<AudioSessionControl>;
    type IntoIter = AudioSessionEnumeratorIter<'a>;

    fn into_iter(self) -> Self::IntoIter {
        let (count, error) = match self.get_count() {
            Ok(count) => (count.max(0), None),
            Err(err) => (0, Some(err)),
        };
        AudioSessionEnumeratorIter {
            enumerator: self,
            index: 0,
            count,
            error,
        }
    }
}

/// Specifies the category of an audio stream.
///
/// Wrapper for
/// [AUDIO_STREAM_CATEGORY](https://learn.microsoft.com/en-us/windows/win32/api/audiosessiontypes/ne-audiosessiontypes-audio_stream_category).
#[derive(Copy, Clone, Debug, PartialEq, Eq, Hash)]
pub enum StreamCategory {
    /// Other audio stream.
    Other,
    /// Media that will only stream when the app is in the foreground. This enumeration value has been deprecated. For
    /// more information, see the Remarks section.
    #[deprecated = "See `Remarks` in the Microsoft documentation."]
    ForegroundOnlyMedia,
    /// Real-time communications, such as VOIP or chat.
    Communications,
    /// Alert sounds.
    Alerts,
    /// Sound effects.
    SoundEffects,
    /// Game sound effects.
    GameEffects,
    /// Background audio for games.
    GameMedia,
    /// Game chat audio. Similar to [StreamCategory::Communications] except that GameChat will not attenuate other
    /// streams.
    GameChat,
    /// Speech.
    Speech,
    /// Stream that includes audio with dialog.
    Movie,
    /// Stream that includes audio without dialog.
    Media,
    /// Media is audio captured with the intent of capturing voice sources located in the ‘far field’. (Far away from
    /// the microphone.)
    FarFieldSpeech,
    /// Media is captured audio that requires consistent speech processing for the captured audio stream across all
    /// Windows devices. Used by applications that process speech data using machine learning algorithms.
    UniformSpeech,
    /// Media is audio captured with the intent of enabling dictation or typing by voice.
    VoiceTyping,
}

impl StreamCategory {
    pub(crate) fn to_raw(self) -> AUDIO_STREAM_CATEGORY {
        #[allow(deprecated)]
        match self {
            StreamCategory::Other => AudioCategory_Other,
            StreamCategory::ForegroundOnlyMedia => AudioCategory_ForegroundOnlyMedia,
            StreamCategory::Communications => AudioCategory_Communications,
            StreamCategory::Alerts => AudioCategory_Alerts,
            StreamCategory::SoundEffects => AudioCategory_SoundEffects,
            StreamCategory::GameEffects => AudioCategory_GameEffects,
            StreamCategory::GameMedia => AudioCategory_GameMedia,
            StreamCategory::GameChat => AudioCategory_GameChat,
            StreamCategory::Speech => AudioCategory_Speech,
            StreamCategory::Movie => AudioCategory_Movie,
            StreamCategory::Media => AudioCategory_Media,
            StreamCategory::FarFieldSpeech => AudioCategory_FarFieldSpeech,
            StreamCategory::UniformSpeech => AudioCategory_UniformSpeech,
            StreamCategory::VoiceTyping => AudioCategory_VoiceTyping,
        }
    }
}

impl fmt::Display for StreamCategory {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        #[allow(deprecated)]
        let name = match *self {
            StreamCategory::Other => "Other",
            StreamCategory::ForegroundOnlyMedia => "ForegroundOnlyMedia",
            StreamCategory::Communications => "Communications",
            StreamCategory::Alerts => "Alerts",
            StreamCategory::SoundEffects => "SoundEffects",
            StreamCategory::GameEffects => "GameEffects",
            StreamCategory::GameMedia => "GameMedia",
            StreamCategory::GameChat => "GameChat",
            StreamCategory::Speech => "Speech",
            StreamCategory::Movie => "Movie",
            StreamCategory::Media => "Media",
            StreamCategory::FarFieldSpeech => "FarFieldSpeech",
            StreamCategory::UniformSpeech => "UniformSpeech",
            StreamCategory::VoiceTyping => "VoiceTyping",
        };
        write!(f, "{name}")
    }
}

/// Defines values that describe the characteristics of an audio stream.
///
/// Wrapper for
/// [AUDCLNT_STREAMOPTIONS](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/ne-audioclient-audclnt_streamoptions).
#[derive(Copy, Clone, Debug, PartialEq, Eq, Hash)]
pub enum StreamOption {
    /// The audio stream is a 'raw' stream that bypasses all signal processing except for endpoint specific, always-on
    /// processing in the Audio Processing Object (APO), driver, and hardware.
    Raw,
    /// The audio client is requesting that the audio engine match the format proposed by the client. The audio engine
    /// will match this format only if the format is supported by the audio driver and associated APOs.
    MatchFormat,
    /// The audio stream is an ambisonics stream.
    Ambisonics,
}

impl StreamOption {
    pub(crate) fn to_raw(self) -> AUDCLNT_STREAMOPTIONS {
        match self {
            StreamOption::Raw => AUDCLNT_STREAMOPTIONS_RAW,
            StreamOption::MatchFormat => AUDCLNT_STREAMOPTIONS_MATCH_FORMAT,
            StreamOption::Ambisonics => AUDCLNT_STREAMOPTIONS_AMBISONICS,
        }
    }
}

impl fmt::Display for StreamOption {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            StreamOption::Raw => write!(f, "Raw"),
            StreamOption::MatchFormat => write!(f, "MatchFormat"),
            StreamOption::Ambisonics => write!(f, "Ambisonics"),
        }
    }
}

/// Struct wrapping an [IAudioSessionControl](https://docs.microsoft.com/en-us/windows/win32/api/audiopolicy/nn-audiopolicy-iaudiosessioncontrol).
#[derive(Debug)]
pub struct AudioSessionControl {
    control: IAudioSessionControl,
}

impl AudioSessionControl {
    /// Get the current session state
    pub fn get_state(&self) -> WasapiRes<SessionState> {
        let state = out(|p| unsafe { self.control.GetState(p) })?;
        #[allow(non_upper_case_globals)]
        let sessionstate = match state {
            AudioSessionStateActive => SessionState::Active,
            AudioSessionStateInactive => SessionState::Inactive,
            AudioSessionStateExpired => SessionState::Expired,
            x => return Err(WasapiError::IllegalSessionState(x)),
        };
        Ok(sessionstate)
    }

    /// Register to receive notifications.
    /// Returns a [EventRegistration] struct.
    /// The notifications are unregistered when this struct is dropped.
    /// Make sure to store the [EventRegistration] in a variable that remains
    /// in scope for as long as the event notifications are needed.
    ///
    /// The function takes ownership of the provided [EventCallbacks].
    pub fn register_session_notification(
        &self,
        callbacks: EventCallbacks,
    ) -> WasapiRes<EventRegistration> {
        let events: IAudioSessionEvents = AudioSessionEvents::new(callbacks).into();

        match unsafe { self.control.RegisterAudioSessionNotification(&events).ok() } {
            Ok(()) => Ok(EventRegistration {
                events,
                control: self.control.clone(),
            }),
            Err(err) => Err(WasapiError::RegisterNotifications(err)),
        }
    }

    /// Get the id of the process that owns this session.
    pub fn get_process_id(&self) -> WasapiRes<u32> {
        let control2: IAudioSessionControl2 = self.control.cast()?;

        Ok(out(|p| unsafe { control2.GetProcessId(p) })?)
    }

    /// Sets the default stream attenuation experience (auto-ducking) provided by the system.
    pub fn set_ducking_preference(&self, preference: bool) -> WasapiRes<()> {
        let control2: IAudioSessionControl2 = self.control.cast()?;

        unsafe { control2.SetDuckingPreference(preference).ok()? };

        Ok(())
    }

    /// Get the display name of this session.
    /// This is empty unless the client that owns the session has set a name.
    /// When it is empty, the volume mixer shows the name of the executable instead.
    pub fn get_display_name(&self) -> WasapiRes<String> {
        let name = out(|p| unsafe { self.control.GetDisplayName(p) })?;

        take_pwstr(name)
    }

    /// Get the path of the icon of this session.
    /// This is empty unless the client that owns the session has set an icon.
    pub fn get_icon_path(&self) -> WasapiRes<String> {
        let path = out(|p| unsafe { self.control.GetIconPath(p) })?;

        take_pwstr(path)
    }

    /// Set the display name of this session, the name the volume mixer shows for it.
    ///
    /// The name lasts as long as the session, and a session lives beyond the stream that
    /// created it, so a name set once is still there when the same session is used again.
    /// Pass a session GUID to [AudioClient::initialize_client] to give separate streams of one
    /// process separate sessions, and so separate names.
    /// The name can also be an indirect string like `@%SystemRoot%\System32\shell32.dll,-1`.
    ///
    /// Registered session callbacks (see [EventCallbacks::set_displayname_callback])
    /// receive a null GUID as the event context.
    ///
    /// WASAPI docs: [IAudioSessionControl::SetDisplayName](https://learn.microsoft.com/en-us/windows/win32/api/audiopolicy/nf-audiopolicy-iaudiosessioncontrol-setdisplayname)
    pub fn set_display_name(&self, name: &str) -> WasapiRes<()> {
        // Keep the HSTRING in a variable, to make sure it outlives the call.
        let w_name = HSTRING::from(name);
        unsafe { self.control.SetDisplayName(&w_name, ptr::null()).ok()? };
        Ok(())
    }

    /// Set the path of the icon the volume mixer shows for this session.
    ///
    /// The path names an icon resource, for example `C:\app.exe,0` or
    /// `%windir%\system32\shell32.dll,-16`.
    /// Like the display name, it lasts as long as the session.
    ///
    /// Registered session callbacks (see [EventCallbacks::set_iconpath_callback])
    /// receive a null GUID as the event context.
    ///
    /// WASAPI docs: [IAudioSessionControl::SetIconPath](https://learn.microsoft.com/en-us/windows/win32/api/audiopolicy/nf-audiopolicy-iaudiosessioncontrol-seticonpath)
    pub fn set_icon_path(&self, path: &str) -> WasapiRes<()> {
        // Keep the HSTRING in a variable, to make sure it outlives the call.
        let w_path = HSTRING::from(path);
        unsafe { self.control.SetIconPath(&w_path, ptr::null()).ok()? };
        Ok(())
    }

    /// Get the identifier of the audio session.
    /// All sessions of the same application on the same device share this identifier.
    pub fn get_session_identifier(&self) -> WasapiRes<String> {
        let control2: IAudioSessionControl2 = self.control.cast()?;
        let id = out(|p| unsafe { control2.GetSessionIdentifier(p) })?;

        take_pwstr(id)
    }

    /// Get the identifier of this particular session instance,
    /// which is unique across all session instances.
    pub fn get_session_instance_identifier(&self) -> WasapiRes<String> {
        let control2: IAudioSessionControl2 = self.control.cast()?;
        let id = out(|p| unsafe { control2.GetSessionInstanceIdentifier(p) })?;

        take_pwstr(id)
    }

    /// Get the [AudioMeterInformation] for reading the peak values of this session.
    pub fn get_audiometerinformation(&self) -> WasapiRes<AudioMeterInformation> {
        let meter: IAudioMeterInformation = self.control.cast()?;

        Ok(AudioMeterInformation { meter })
    }
}

/// Struct wrapping an [IAudioMeterInformation](https://learn.microsoft.com/en-us/windows/win32/api/endpointvolume/nn-endpointvolume-iaudiometerinformation).
///
/// The peak values are the peaks of the samples that were processed
/// since the previous call, and are not affected by the volume settings.
#[derive(Debug)]
pub struct AudioMeterInformation {
    meter: IAudioMeterInformation,
}

impl AudioMeterInformation {
    /// Get the peak value of the channel with the largest peak,
    /// as a value between 0.0 and 1.0.
    pub fn get_peak_value(&self) -> WasapiRes<f32> {
        Ok(out(|p| unsafe { self.meter.GetPeakValue(p) })?)
    }

    /// Get the number of channels that the peak meter monitors.
    pub fn get_metering_channel_count(&self) -> WasapiRes<u32> {
        Ok(out(|p| unsafe { self.meter.GetMeteringChannelCount(p) })?)
    }

    /// Get the peak value of each channel, as values between 0.0 and 1.0.
    pub fn get_channels_peak_values(&self) -> WasapiRes<Vec<f32>> {
        let nbr_channels = self.get_metering_channel_count()?;
        let mut peaks = vec![0.0; nbr_channels as usize];
        unsafe {
            self.meter
                .GetChannelsPeakValues(nbr_channels, peaks.as_mut_ptr())
                .ok()?
        };
        Ok(peaks)
    }

    /// Query which functions the audio endpoint device implements in hardware.
    /// This is only meaningful for a meter that was fetched from a [Device],
    /// a meter belonging to a session always reports no hardware support.
    pub fn query_hardware_support(&self) -> WasapiRes<HardwareSupport> {
        let mask = out(|p| unsafe { self.meter.QueryHardwareSupport(p) })?;

        Ok(HardwareSupport::new(mask))
    }
}

/// Struct representing the [ENDPOINT_HARDWARE_SUPPORT_XXX constants](https://learn.microsoft.com/en-us/windows/win32/coreaudio/endpoint-hardware-support-xxx-constants),
/// describing which functions an audio endpoint device implements in hardware.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
pub struct HardwareSupport {
    /// ENDPOINT_HARDWARE_SUPPORT_VOLUME
    pub volume: bool,
    /// ENDPOINT_HARDWARE_SUPPORT_MUTE
    pub mute: bool,
    /// ENDPOINT_HARDWARE_SUPPORT_METER
    pub meter: bool,
}

impl HardwareSupport {
    /// Create a new [HardwareSupport] struct from a `u32` value.
    pub fn new(mask: u32) -> Self {
        HardwareSupport {
            volume: mask & ENDPOINT_HARDWARE_SUPPORT_VOLUME > 0,
            mute: mask & ENDPOINT_HARDWARE_SUPPORT_MUTE > 0,
            meter: mask & ENDPOINT_HARDWARE_SUPPORT_METER > 0,
        }
    }
}

/// Struct wrapping an [IAudioEndpointVolume](https://learn.microsoft.com/en-us/windows/win32/api/endpointvolume/nn-endpointvolume-iaudioendpointvolume).
///
/// This is the volume of the device itself, shared by everything that uses it.
/// On a device without hardware volume it has no effect on exclusive mode streams,
/// see [AudioMeterInformation::query_hardware_support].
#[derive(Debug)]
pub struct AudioEndpointVolume {
    volume: IAudioEndpointVolume,
}

impl AudioEndpointVolume {
    /// Get the volume range, as the minimum, maximum and step size in dB.
    pub fn get_volume_range(&self) -> WasapiRes<(f32, f32, f32)> {
        let (mut min, mut max, mut step) = (0.0, 0.0, 0.0);
        unsafe {
            self.volume
                .GetVolumeRange(&mut min, &mut max, &mut step)
                .ok()?
        };
        Ok((min, max, step))
    }

    /// Get the master volume level in dB.
    pub fn get_master_volume_level(&self) -> WasapiRes<f32> {
        Ok(out(|p| unsafe { self.volume.GetMasterVolumeLevel(p) })?)
    }

    /// Set the master volume level in dB.
    /// A level outside of the range from [AudioEndpointVolume::get_volume_range] gives an error.
    ///
    /// The `context` is passed on to the registered callbacks,
    /// where it can be used to tell the changes made by the application from others.
    /// `None` reaches them as a null GUID.
    pub fn set_master_volume_level(&self, level: f32, context: Option<GUID>) -> WasapiRes<()> {
        let context = context.as_ref().map_or(ptr::null(), ptr::from_ref);
        unsafe { self.volume.SetMasterVolumeLevel(level, context).ok()? };
        Ok(())
    }

    /// Get the master volume level as a value between 0.0 and 1.0.
    /// This is the position on an audio-tapered curve, not a gain.
    pub fn get_master_volume_level_scalar(&self) -> WasapiRes<f32> {
        Ok(out(|p| unsafe {
            self.volume.GetMasterVolumeLevelScalar(p)
        })?)
    }

    /// Get the mute state.
    pub fn get_mute(&self) -> WasapiRes<bool> {
        Ok(out(|p| unsafe { self.volume.GetMute(p) })?.as_bool())
    }

    /// Set the mute state.
    /// The `context` works as for [AudioEndpointVolume::set_master_volume_level].
    pub fn set_mute(&self, mute: bool, context: Option<GUID>) -> WasapiRes<()> {
        let context = context.as_ref().map_or(ptr::null(), ptr::from_ref);
        unsafe { self.volume.SetMute(mute, context).ok()? };
        Ok(())
    }

    /// Register to receive notifications when the volume or mute state changes.
    /// The parameters of the callback are the new volume as a value between 0.0 and 1.0,
    /// the new mute state, and the event context of the change.
    ///
    /// Returns an [EndpointVolumeRegistration] struct.
    /// The notifications are unregistered when this struct is dropped.
    ///
    /// The callback is called from a thread owned by the Windows audio system.
    /// It should return quickly, and must not drop the [EndpointVolumeRegistration]
    /// or the [AudioEndpointVolume], since that can deadlock.
    pub fn register_change_notification(
        &self,
        callback: impl Fn(f32, bool, GUID) + 'static + Sync + Send,
    ) -> WasapiRes<EndpointVolumeRegistration> {
        let callback: IAudioEndpointVolumeCallback = EndpointVolumeCallback::new(callback).into();

        match unsafe { self.volume.RegisterControlChangeNotify(&callback).ok() } {
            Ok(()) => Ok(EndpointVolumeRegistration {
                callback,
                volume: self.volume.clone(),
            }),
            Err(err) => Err(WasapiError::RegisterNotifications(err)),
        }
    }
}

/// Struct for keeping track of the registered endpoint volume notifications.
#[derive(Debug)]
pub struct EndpointVolumeRegistration {
    callback: IAudioEndpointVolumeCallback,
    volume: IAudioEndpointVolume,
}

impl Drop for EndpointVolumeRegistration {
    fn drop(&mut self) {
        let _ = unsafe {
            self.volume
                .UnregisterControlChangeNotify(&self.callback)
                .ok()
        };
    }
}

/// Struct for keeping track of the registered notifications.
#[derive(Debug)]
pub struct EventRegistration {
    events: IAudioSessionEvents,
    control: IAudioSessionControl,
}

impl Drop for EventRegistration {
    fn drop(&mut self) {
        let _ = unsafe {
            self.control
                .UnregisterAudioSessionNotification(&self.events)
                .ok()
        };
    }
}

/// Struct wrapping an [IAudioClock](https://docs.microsoft.com/en-us/windows/win32/api/audioclient/nn-audioclient-iaudioclock).
#[derive(Debug)]
pub struct AudioClock {
    clock: IAudioClock,
}

impl AudioClock {
    /// Get the frequency for this [AudioClock].
    /// Note that the unit for the value is undefined.
    pub fn get_frequency(&self) -> WasapiRes<u64> {
        let freq = out(|p| unsafe { self.clock.GetFrequency(p) })?;
        Ok(freq)
    }

    /// Get the current device position. Returns the position, as well as the value of the
    /// performance counter at the time the position values was taken.
    /// The unit for the position value is undefined, but the frequency and position values are
    /// in the same unit. Dividing the position with the frequency gets the position in seconds.
    pub fn get_position(&self) -> WasapiRes<(u64, u64)> {
        let mut pos = 0;
        let mut timer = 0;
        unsafe { self.clock.GetPosition(&mut pos, Some(&mut timer)).ok()? };
        Ok((pos, timer))
    }
}

/// Take enough bytes from the front of `src` to fill `dest`, and remove them from `src`.
///
/// A [VecDeque] is a ring buffer, so its contents are one or two contiguous runs rather
/// than a single slice. Copying run by run costs at most two `memcpy` calls and one head
/// index update, where draining the deque a byte at a time costs a function call and a
/// pair of index updates per byte. For an 8 channel stream at 192 kHz that is six
/// million calls per second on the callback thread instead of two copies, which is
/// enough to show up as a bottleneck. The same pattern was measured at around half the
/// run time of the CoreAudio callback in CamillaDSP, see
/// <https://github.com/HEnquist/camilladsp/issues/534>.
///
/// Panics when `src` holds fewer than `dest.len()` bytes, so callers check the length
/// first and report it as a [WasapiError::DataLengthTooShort].
fn copy_from_deque(dest: &mut [u8], src: &mut VecDeque<u8>) {
    let wanted = dest.len();
    let (front, back) = src.as_slices();
    let from_front = front.len().min(wanted);
    dest[..from_front].copy_from_slice(&front[..from_front]);
    // Whatever is left comes from the run at the start of the allocation. Both slices
    // are empty when the deque did not wrap, and copying an empty slice is a no-op.
    dest[from_front..].copy_from_slice(&back[..wanted - from_front]);
    // A front anchored drain moves the head index and leaves the data where it is.
    src.drain(..wanted);
}

/// Struct wrapping an [IAudioRenderClient](https://docs.microsoft.com/en-us/windows/win32/api/audioclient/nn-audioclient-iaudiorenderclient).
#[derive(Debug)]
pub struct AudioRenderClient {
    client: IAudioRenderClient,
    bytes_per_frame: usize,
}

impl AudioRenderClient {
    /// Write raw bytes data to a device from a slice.
    /// The whole slice is written, so its length decides the number of frames.
    /// The number of frames that fit should first be checked with the
    /// [AudioClient::get_available_space_in_frames()] method.
    /// The buffer_flags argument can be used to mark a buffer as silent.
    ///
    /// Returns [WasapiError::DataLengthMismatch] if the slice does not hold a whole number of frames.
    pub fn write_to_device(&self, data: &[u8], buffer_flags: Option<BufferFlags>) -> WasapiRes<()> {
        // The frame size is zero when the client was not initialised through this crate.
        // Any data is then a mismatch, as when the caller gave the frame count.
        let nbr_frames = data.len().checked_div(self.bytes_per_frame).unwrap_or(0);
        let nbr_bytes = nbr_frames * self.bytes_per_frame;
        if nbr_bytes != data.len() {
            return Err(WasapiError::DataLengthMismatch {
                received: data.len(),
                expected: nbr_bytes,
            });
        }
        if nbr_frames == 0 {
            return Ok(());
        }
        let mut bufferptr = ptr::null_mut();
        unsafe {
            self.client
                .GetBuffer(nbr_frames as u32, &mut bufferptr)
                .ok()?
        };
        let bufferslice = unsafe { slice::from_raw_parts_mut(bufferptr, nbr_bytes) };
        bufferslice.copy_from_slice(data);
        let flags = match buffer_flags {
            Some(bflags) => bflags.to_u32(),
            None => 0,
        };
        unsafe { self.client.ReleaseBuffer(nbr_frames as u32, flags).ok()? };
        trace!("wrote {nbr_frames} frames");
        Ok(())
    }

    /// Write raw bytes data to a device from a deque.
    /// The number of frames to write should first be checked with the
    /// [AudioClient::get_available_space_in_frames()] method.
    /// The buffer_flags argument can be used to mark a buffer as silent.
    pub fn write_to_device_from_deque(
        &self,
        nbr_frames: usize,
        data: &mut VecDeque<u8>,
        buffer_flags: Option<BufferFlags>,
    ) -> WasapiRes<()> {
        if nbr_frames == 0 {
            return Ok(());
        }
        let nbr_bytes = nbr_frames * self.bytes_per_frame;
        if nbr_bytes > data.len() {
            return Err(WasapiError::DataLengthTooShort {
                received: data.len(),
                expected: nbr_bytes,
            });
        }
        let mut bufferptr = ptr::null_mut();
        unsafe {
            self.client
                .GetBuffer(nbr_frames as u32, &mut bufferptr)
                .ok()?
        };
        let bufferslice = unsafe { slice::from_raw_parts_mut(bufferptr, nbr_bytes) };
        copy_from_deque(bufferslice, data);
        let flags = match buffer_flags {
            Some(bflags) => bflags.to_u32(),
            None => 0,
        };
        unsafe { self.client.ReleaseBuffer(nbr_frames as u32, flags).ok()? };
        trace!("wrote {nbr_frames} frames");
        Ok(())
    }
}

/// Struct representing information on data read from an audio client buffer.
/// The default value is the same as [BufferInfo::none].
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Hash)]
pub struct BufferInfo {
    /// Decoded audio client flags.
    pub flags: BufferFlags,
    /// The index of the first frame that was read from the buffer.
    pub index: u64,
    /// The timestamp in 100-nanosecond units of the first frame that was read from the buffer.
    pub timestamp: u64,
}

impl BufferInfo {
    /// Creates a new [BufferInfo] struct from the `u32` flags value, and `u64` index and timestamp.
    pub fn new(flags: u32, index: u64, timestamp: u64) -> Self {
        Self {
            flags: BufferFlags::new(flags),
            index,
            timestamp,
        }
    }

    /// Create a new [BufferInfo] struct with no flags set, and index and timestamp set to zero.
    pub fn none() -> Self {
        Self {
            flags: BufferFlags::none(),
            index: 0,
            timestamp: 0,
        }
    }
}

/// Struct representing the [ _AUDCLNT_BUFFERFLAGS enum values](https://docs.microsoft.com/en-us/windows/win32/api/audioclient/ne-audioclient-_audclnt_bufferflags).
/// The default value is the same as [BufferFlags::none].
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq, Hash)]
pub struct BufferFlags {
    /// AUDCLNT_BUFFERFLAGS_DATA_DISCONTINUITY
    pub data_discontinuity: bool,
    /// AUDCLNT_BUFFERFLAGS_SILENT
    pub silent: bool,
    /// AUDCLNT_BUFFERFLAGS_TIMESTAMP_ERROR
    pub timestamp_error: bool,
}

impl BufferFlags {
    /// Create a new [BufferFlags] struct from a `u32` value.
    pub fn new(flags: u32) -> Self {
        BufferFlags {
            data_discontinuity: flags & AUDCLNT_BUFFERFLAGS_DATA_DISCONTINUITY > 0,
            silent: flags & AUDCLNT_BUFFERFLAGS_SILENT > 0,
            timestamp_error: flags & AUDCLNT_BUFFERFLAGS_TIMESTAMP_ERROR > 0,
        }
    }

    /// Create a new [BufferFlags] struct with all flags set to false.
    pub fn none() -> Self {
        BufferFlags {
            data_discontinuity: false,
            silent: false,
            timestamp_error: false,
        }
    }

    /// Convert a [BufferFlags] struct to a `u32` value.
    pub fn to_u32(&self) -> u32 {
        let mut value = 0;
        if self.data_discontinuity {
            value += AUDCLNT_BUFFERFLAGS_DATA_DISCONTINUITY;
        }
        if self.silent {
            value += AUDCLNT_BUFFERFLAGS_SILENT;
        }
        if self.timestamp_error {
            value += AUDCLNT_BUFFERFLAGS_TIMESTAMP_ERROR;
        }
        value
    }
}

/// Struct wrapping an [IAudioCaptureClient](https://docs.microsoft.com/en-us/windows/win32/api/audioclient/nn-audioclient-iaudiocaptureclient).
#[derive(Debug)]
pub struct AudioCaptureClient {
    client: IAudioCaptureClient,
    sharemode: Option<ShareMode>,
    bytes_per_frame: usize,
}

impl AudioCaptureClient {
    /// Get number of frames in next packet when in shared mode.
    /// In exclusive mode it returns `None`, instead use [AudioClient::get_buffer_size()] or [AudioClient::get_current_padding()].
    /// See [IAudioCaptureClient::GetNextPacketSize](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nf-audioclient-iaudiocaptureclient-getnextpacketsize).
    pub fn get_next_packet_size(&self) -> WasapiRes<Option<u32>> {
        if let Some(ShareMode::Exclusive) = self.sharemode {
            return Ok(None);
        }
        let nbr_frames = out(|p| unsafe { self.client.GetNextPacketSize(p) })?;
        Ok(Some(nbr_frames))
    }

    /// Read raw bytes from a device into a slice. Returns the number of frames
    /// that was read, and the `BufferInfo` describing the buffer that the data was read from.
    /// The slice must be large enough to hold all data.
    /// If it is not, this returns [WasapiError::DataLengthTooShort] and leaves the packet
    /// unread, so the next call returns the same packet.
    /// Calling again with the same slice therefore fails the same way every time,
    /// while the capture buffer fills up behind the unread packet.
    /// Use the `expected` frame count from the error to size a slice that fits.
    /// If it is longer than needed, the unused elements will not be modified.
    /// Packets flagged as silent are written as zeros, since WASAPI says their data should be ignored.
    pub fn read_from_device(&self, data: &mut [u8]) -> WasapiRes<(u32, BufferInfo)> {
        let data_len_in_frames = data.len() / self.bytes_per_frame;
        if data_len_in_frames == 0 {
            return Ok((0, BufferInfo::none()));
        }
        let mut buffer_ptr = ptr::null_mut();
        let mut nbr_frames_returned = 0;
        let mut index: u64 = 0;
        let mut timestamp: u64 = 0;
        let mut flags = 0;
        unsafe {
            self.client
                .GetBuffer(
                    &mut buffer_ptr,
                    &mut nbr_frames_returned,
                    &mut flags,
                    Some(&mut index),
                    Some(&mut timestamp),
                )
                .ok()?
        };
        let buffer_info = BufferInfo::new(flags, index, timestamp);
        if nbr_frames_returned == 0 {
            unsafe { self.client.ReleaseBuffer(nbr_frames_returned).ok()? };
            return Ok((0, buffer_info));
        }
        if data_len_in_frames < nbr_frames_returned as usize {
            // Releasing zero frames leaves the packet unread, so that a retry with a
            // larger buffer gets it again. If that release fails, the packet state is
            // unknown, and the release error is the one the caller needs to see.
            unsafe { self.client.ReleaseBuffer(0).ok()? };
            return Err(WasapiError::DataLengthTooShort {
                received: data_len_in_frames,
                expected: nbr_frames_returned as usize,
            });
        }
        let len_in_bytes = nbr_frames_returned as usize * self.bytes_per_frame;
        if buffer_info.flags.silent {
            data[..len_in_bytes].fill(0);
        } else {
            let bufferslice = unsafe { slice::from_raw_parts(buffer_ptr, len_in_bytes) };
            data[..len_in_bytes].copy_from_slice(bufferslice);
        }
        unsafe { self.client.ReleaseBuffer(nbr_frames_returned).ok()? };
        trace!("read {nbr_frames_returned} frames");
        Ok((nbr_frames_returned, buffer_info))
    }

    /// Read raw bytes data from a device into a deque.
    /// Returns the [BufferInfo] describing the buffer that the data was read from.
    /// Packets flagged as silent are written as zeros, since WASAPI says their data should be ignored.
    pub fn read_from_device_to_deque(&self, data: &mut VecDeque<u8>) -> WasapiRes<BufferInfo> {
        let mut buffer_ptr = ptr::null_mut();
        let mut nbr_frames_returned = 0;
        let mut index: u64 = 0;
        let mut timestamp: u64 = 0;
        let mut flags = 0;
        unsafe {
            self.client
                .GetBuffer(
                    &mut buffer_ptr,
                    &mut nbr_frames_returned,
                    &mut flags,
                    Some(&mut index),
                    Some(&mut timestamp),
                )
                .ok()?
        };
        let buffer_info = BufferInfo::new(flags, index, timestamp);
        if nbr_frames_returned == 0 {
            // There is no need to release a buffer of 0 bytes
            return Ok(buffer_info);
        }
        let len_in_bytes = nbr_frames_returned as usize * self.bytes_per_frame;
        let old_len = data.len();
        if buffer_info.flags.silent {
            data.resize(old_len + len_in_bytes, 0);
        } else {
            let bufferslice = unsafe { slice::from_raw_parts(buffer_ptr, len_in_bytes) };
            // Extending from a slice of a `Copy` type reserves once and then memcpies,
            // rather than pushing a byte at a time. See [copy_from_deque] for why that
            // matters on an audio callback thread.
            data.extend(bufferslice);
        }
        if let Err(err) = unsafe { self.client.ReleaseBuffer(nbr_frames_returned).ok() } {
            // Take the packet back out, so that an error always means nothing was read.
            data.truncate(old_len);
            return Err(err.into());
        }
        trace!("read {nbr_frames_returned} frames");
        Ok(buffer_info)
    }

    /// Get the sharemode for this [AudioCaptureClient].
    /// The sharemode is decided when the client is initialized.
    pub fn get_sharemode(&self) -> Option<ShareMode> {
        self.sharemode
    }
}

/// Struct wrapping a handle to an [Event Object](https://docs.microsoft.com/en-us/windows/win32/sync/event-objects).
#[derive(Debug)]
pub struct Handle {
    handle: HANDLE,
}

/// SAFETY:
/// The inner `HANDLE` always represents a thread synchronization object, and is thus thread-safe itself.
/// See <https://learn.microsoft.com/en-us/windows/win32/api/synchapi/nf-synchapi-createeventa>
unsafe impl Send for Handle {}
unsafe impl Sync for Handle {}

impl Drop for Handle {
    fn drop(&mut self) {
        let _ = unsafe { CloseHandle(self.handle) };
    }
}

impl Handle {
    /// Wait for an event on a handle, with a timeout given in ms
    pub fn wait_for_event(&self, timeout_ms: u32) -> WasapiRes<()> {
        let retval = unsafe { WaitForSingleObject(self.handle, timeout_ms) };
        if retval != WAIT_OBJECT_0 {
            return Err(WasapiError::EventTimeout);
        }
        Ok(())
    }
}

impl std::os::windows::io::AsRawHandle for Handle {
    /// Returns the raw event handle.
    ///
    /// This is for waiting on more than this one event, with `WaitForMultipleObjects`
    /// for instance, so that a stream can be woken by a shutdown event of its own as
    /// well as by the device.
    ///
    /// The handle is borrowed rather than given away.
    /// The [Handle] keeps ownership and closes the event when it is dropped, so the
    /// returned value is only guaranteed to be valid while the [Handle] has not yet
    /// been destroyed, and it __must not__ be closed by the caller.
    fn as_raw_handle(&self) -> std::os::windows::io::RawHandle {
        self.handle
    }
}

// Struct wrapping an [IAudioEffectsManager](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nn-audioclient-iaudioeffectsmanager).
#[derive(Debug)]
pub struct AudioEffectsManager {
    manager: IAudioEffectsManager,
}

/// An audio effect on a stream, mirroring an
/// [AUDIO_EFFECT](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/ns-audioclient-audio_effect).
#[derive(Clone, Copy, Debug, Eq, PartialEq, Hash)]
#[non_exhaustive]
pub struct AudioEffect {
    /// The type of the effect, one of the `AUDIO_EFFECT_TYPE_XXX` GUIDs from ksmedia.h,
    /// for example [AUDIO_EFFECT_TYPE_ACOUSTIC_ECHO_CANCELLATION](crate::AUDIO_EFFECT_TYPE_ACOUSTIC_ECHO_CANCELLATION).
    pub id: windows_core::GUID,
    /// Whether the state of the effect can be changed.
    pub can_set_state: bool,
    /// Whether the effect is on.
    pub enabled: bool,
}

impl AudioEffect {
    fn from_raw(effect: &AUDIO_EFFECT) -> Self {
        AudioEffect {
            id: effect.id,
            can_set_state: effect.canSetState.as_bool(),
            enabled: effect.state == AUDIO_EFFECT_STATE_ON,
        }
    }
}

impl AudioEffectsManager {
    /// Gets the current list of audio effects for the associated audio stream.
    pub fn get_audio_effects(&self) -> WasapiRes<Option<Vec<AudioEffect>>> {
        let mut audio_effects: *mut AUDIO_EFFECT = std::ptr::null_mut();
        let mut num_effects: u32 = 0;

        unsafe {
            self.manager
                .GetAudioEffects(&mut audio_effects, &mut num_effects)
                .ok()?;
        }

        let effects = if num_effects > 0 {
            let effects_slice =
                unsafe { slice::from_raw_parts(audio_effects, num_effects as usize) };
            Some(effects_slice.iter().map(AudioEffect::from_raw).collect())
        } else {
            None
        };

        if !audio_effects.is_null() {
            // Free the memory allocated for the audio effects.
            unsafe { CoTaskMemFree(audio_effects.cast()) };
        }

        Ok(effects)
    }
}

/// Struct wrapping an [AcousticEchoCancellationControl](https://learn.microsoft.com/en-us/windows/win32/api/audioclient/nn-audioclient-iacousticechocancellationcontrol).
#[derive(Debug)]
pub struct AcousticEchoCancellationControl {
    control: IAcousticEchoCancellationControl,
}

impl AcousticEchoCancellationControl {
    /// Sets the audio render endpoint to be used as the reference stream for acoustic echo cancellation (AEC).
    ///
    /// # Parameters
    /// - `endpoint_id`: An optional string containing the device ID of the audio render endpoint to use as the loopback reference.
    ///   If set to `None`, Windows will automatically select the reference device.
    ///   You can obtain the device ID by calling [Device::get_id()].
    ///
    /// # Errors
    /// Returns an error if setting the echo cancellation render endpoint fails.
    pub fn set_echo_cancellation_render_endpoint(
        &self,
        endpoint_id: Option<String>,
    ) -> WasapiRes<()> {
        // Keep the HSTRING in a variable, to make sure it outlives the call to
        // SetEchoCancellationRenderEndpoint.
        let w_id = endpoint_id.map(HSTRING::from);
        let endpoint_id = match &w_id {
            Some(id) => PCWSTR::from_raw(id.as_ptr()),
            None => PCWSTR::null(),
        };
        unsafe {
            self.control
                .SetEchoCancellationRenderEndpoint(endpoint_id)
                .ok()?
        };
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A deque holding `contents`, laid out so that it wraps around the end of its
    /// allocation and `as_slices` returns two non empty runs.
    ///
    /// Built by walking the head index into the middle of the allocation with pushes
    /// and pops, and then filling the deque, so the last bytes run off the end and
    /// continue at the start. The assertion is on the fixture rather than on the code
    /// under test: a deque that came out contiguous would make every test below pass
    /// without ever reaching the second run.
    fn wrapped(contents: &[u8]) -> VecDeque<u8> {
        let mut deque: VecDeque<u8> = VecDeque::with_capacity(contents.len());
        for _ in 0..contents.len() / 2 {
            deque.push_back(0);
            deque.pop_front();
        }
        deque.extend(contents);
        assert!(
            !deque.as_slices().1.is_empty(),
            "the fixture deque came out contiguous, so it would not exercise the \
             wrapped path"
        );
        deque
    }

    /// Bytes are taken in order from a wrapped deque, across both runs.
    #[test]
    fn copy_across_both_runs() {
        let contents: Vec<u8> = (0..64).collect();
        let mut deque = wrapped(&contents);
        // The head sits at 32, so 40 bytes spans the end of the allocation.
        let mut dest = [0u8; 40];
        copy_from_deque(&mut dest, &mut deque);
        assert_eq!(
            &dest[..],
            &contents[..40],
            "the wrong bytes were copied out"
        );
        assert_eq!(
            Vec::from(deque),
            contents[40..],
            "the wrong bytes were left behind"
        );
    }

    /// A read that fits inside the first run leaves the second one alone.
    #[test]
    fn copy_within_the_first_run() {
        let contents: Vec<u8> = (0..64).collect();
        let mut deque = wrapped(&contents);
        let mut dest = [0u8; 16];
        copy_from_deque(&mut dest, &mut deque);
        assert_eq!(
            &dest[..],
            &contents[..16],
            "the wrong bytes were copied out"
        );
        assert_eq!(
            Vec::from(deque),
            contents[16..],
            "the wrong bytes were left behind"
        );
    }

    /// Taking everything empties the deque rather than leaving a stray byte.
    #[test]
    fn copy_the_whole_deque() {
        let contents: Vec<u8> = (0..64).collect();
        let mut deque = wrapped(&contents);
        let mut dest = [0u8; 64];
        copy_from_deque(&mut dest, &mut deque);
        assert_eq!(&dest[..], &contents[..], "the wrong bytes were copied out");
        assert!(deque.is_empty(), "{} bytes were left behind", deque.len());
    }

    /// A zero length copy is a no-op. The callers return early before reaching this,
    /// but an empty destination must not drain anything if that ever changes.
    #[test]
    fn copy_nothing() {
        let contents: Vec<u8> = (0..64).collect();
        let mut deque = wrapped(&contents);
        copy_from_deque(&mut [], &mut deque);
        assert_eq!(
            Vec::from(deque),
            contents,
            "an empty copy changed the deque"
        );
    }

    /// A contiguous deque is the common case, and has an empty second run.
    #[test]
    fn copy_from_a_contiguous_deque() {
        let contents: Vec<u8> = (0..64).collect();
        let mut deque = VecDeque::from(contents.clone());
        assert!(
            deque.as_slices().1.is_empty(),
            "the fixture already wrapped"
        );
        let mut dest = [0u8; 40];
        copy_from_deque(&mut dest, &mut deque);
        assert_eq!(
            &dest[..],
            &contents[..40],
            "the wrong bytes were copied out"
        );
        assert_eq!(
            Vec::from(deque),
            contents[40..],
            "the wrong bytes were left behind"
        );
    }
}
