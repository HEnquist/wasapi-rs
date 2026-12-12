//! Activation through `ActivateAudioInterfaceAsync`, and the [PendingActivation] it gives.
//!
//! The public constructors live on the types they make, as pairs of a blocking one and
//! a `_nonblocking` one. They pass in the interface to activate and a closure that wraps it.

use crate::api::{WasapiRes, take_pwstr};
use crate::bindings::{
    AUDIOCLIENT_ACTIVATION_PARAMS, AUDIOCLIENT_ACTIVATION_PARAMS_0,
    AUDIOCLIENT_ACTIVATION_TYPE_PROCESS_LOOPBACK, AUDIOCLIENT_PROCESS_LOOPBACK_PARAMS,
    ActivateAudioInterfaceAsync, BLOB, DEVINTERFACE_AUDIO_CAPTURE, DEVINTERFACE_AUDIO_RENDER,
    E_INVALIDARG, E_POINTER, IActivateAudioInterfaceAsyncOperation,
    IActivateAudioInterfaceCompletionHandler, IActivateAudioInterfaceCompletionHandler_Impl,
    IAudioClient, PROCESS_LOOPBACK_MODE_EXCLUDE_TARGET_PROCESS_TREE,
    PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE, PROPVARIANT, S_OK, StringFromIID,
    VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK, VT_BLOB, out, tagPROPVARIANT_0, tagPROPVARIANT_0_0,
    tagPROPVARIANT_0_0_0,
};
use crate::{Direction, WasapiError};
use std::fmt;
use std::mem::{ManuallyDrop, size_of};
use std::pin::Pin;
use std::ptr;
use std::sync::{Arc, Condvar, Mutex, MutexGuard, PoisonError};
use std::task::{Context, Poll, Waker};
use windows_core::{HRESULT, HSTRING, IUnknown, Interface, PCWSTR, PWSTR, Ref, implement};

/// The activation parameters of a process loopback client.
///
/// The `PROPVARIANT` points at the parameters next to it, so this lives in a `Box`.
/// The Microsoft documentation does not say how long Windows may read the parameters,
/// so the completion handler owns the box and keeps it until the activation has completed.
struct LoopbackParams {
    params: AUDIOCLIENT_ACTIVATION_PARAMS,
    prop: PROPVARIANT,
}

// SAFETY:
// The only pointer inside is the one in `prop`, and it points into the same box.
// Nothing reads or writes the fields once the box is built, apart from Windows during
// the activation.
unsafe impl Send for LoopbackParams {}
unsafe impl Sync for LoopbackParams {}

impl LoopbackParams {
    fn new(process_id: u32, include_tree: bool) -> Box<Self> {
        let mode = if include_tree {
            PROCESS_LOOPBACK_MODE_INCLUDE_TARGET_PROCESS_TREE
        } else {
            PROCESS_LOOPBACK_MODE_EXCLUDE_TARGET_PROCESS_TREE
        };
        let params = AUDIOCLIENT_ACTIVATION_PARAMS {
            ActivationType: AUDIOCLIENT_ACTIVATION_TYPE_PROCESS_LOOPBACK,
            Anonymous: AUDIOCLIENT_ACTIVATION_PARAMS_0 {
                ProcessLoopbackParams: AUDIOCLIENT_PROCESS_LOOPBACK_PARAMS {
                    TargetProcessId: process_id,
                    ProcessLoopbackMode: mode,
                },
            },
        };
        let blob = |data: *mut u8| PROPVARIANT {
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
        let mut boxed = Box::new(LoopbackParams {
            params,
            prop: blob(ptr::null_mut()),
        });
        // The box is in place now, so the pointer stays valid for as long as the box lives.
        boxed.prop = blob(ptr::from_mut(&mut boxed.params).cast());
        boxed
    }
}

/// Turns the interface from a finished activation into the wrapper that was asked for.
type BuildFn<T> = Box<dyn Fn(IUnknown) -> WasapiRes<T> + Send + Sync>;

/// What a [PendingActivation] and its completion handler share.
struct ActivationState<T> {
    slot: Mutex<ActivationSlot<T>>,
    completed: Condvar,
    build: BuildFn<T>,
}

struct ActivationSlot<T> {
    /// Set by the completion handler, taken by the [PendingActivation].
    result: Option<WasapiRes<T>>,
    /// Set once the result has been taken, to catch a poll after completion.
    taken: bool,
    /// The waker of the last poll that returned `Pending`.
    waker: Option<Waker>,
}

impl<T> ActivationState<T> {
    /// Lock the slot. The lock is never held across anything that can panic,
    /// but a poisoned lock is taken anyway, since the completion handler must not panic.
    fn lock(&self) -> MutexGuard<'_, ActivationSlot<T>> {
        self.slot.lock().unwrap_or_else(PoisonError::into_inner)
    }
}

/// The side of [ActivationState] that the completion handler sees,
/// so that the handler does not need to be generic.
trait ActivationSink: Send + Sync {
    fn complete(&self, interface: windows_core::Result<IUnknown>);
}

impl<T: Send> ActivationSink for ActivationState<T> {
    fn complete(&self, interface: windows_core::Result<IUnknown>) {
        let result = interface
            .map_err(WasapiError::from)
            .and_then(|interface| (self.build)(interface));
        let waker = {
            let mut slot = self.lock();
            slot.result = Some(result);
            slot.waker.take()
        };
        self.completed.notify_all();
        if let Some(waker) = waker {
            waker.wake();
        }
    }
}

#[implement(IActivateAudioInterfaceCompletionHandler)]
struct Handler {
    sink: Arc<dyn ActivationSink>,
    _params: Option<Box<LoopbackParams>>,
}

/// Get the activated interface from a finished operation.
fn activated_interface(
    operation: Ref<IActivateAudioInterfaceAsyncOperation>,
) -> windows_core::Result<IUnknown> {
    let operation = operation.ok()?;
    let mut interface: Option<IUnknown> = None;
    let mut result = HRESULT::default();
    unsafe {
        operation
            .GetActivateResult(&mut result, &mut interface)
            .ok()?
    };
    result.ok()?;
    interface.ok_or_else(|| E_POINTER.into())
}

impl IActivateAudioInterfaceCompletionHandler_Impl for Handler_Impl {
    fn ActivateCompleted(&self, operation: Ref<IActivateAudioInterfaceAsyncOperation>) -> HRESULT {
        // This runs on a worker thread in the MTA, so the result is fetched and wrapped here,
        // and the thread that polls or waits never needs COM.
        self.sink.complete(activated_interface(operation));
        S_OK
    }
}

/// An activation that has been started, and that can be awaited or waited for.
///
/// Some ways of making an [AudioClient](crate::AudioClient),
/// an [AudioMeterInformation](crate::AudioMeterInformation) or an
/// [AudioSessionManager](crate::AudioSessionManager) go through
/// [ActivateAudioInterfaceAsync](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nf-mmdeviceapi-activateaudiointerfaceasync),
/// which starts the activation and reports back to a completion handler.
/// Each of them comes in two forms.
/// The blocking one, for example [AudioClient::from_device_path](crate::AudioClient::from_device_path),
/// waits until it is done.
/// The one with a `_nonblocking` suffix, for example
/// [AudioClient::from_device_path_nonblocking](crate::AudioClient::from_device_path_nonblocking),
/// starts the same activation and returns a [PendingActivation] right away.
/// The result is then had with `.await` or with [PendingActivation::wait].
///
/// Activation normally takes well under a millisecond, so the blocking constructors are fine
/// for most uses.
/// The exception is the first activation of a capture device in a packaged app,
/// which may show a consent prompt for microphone access.
/// The Microsoft documentation says that this activation must then be started on the main
/// UI thread, and a blocking constructor would hold that thread until the user has answered.
///
/// The activation is started on the calling thread,
/// which must have COM initialised as for the blocking constructors.
/// Errors from starting it are returned right away,
/// as an `Err` from the `_nonblocking` constructor.
/// The result is collected by the completion handler, which Windows calls on a worker thread
/// in the MTA.
/// The thread that polls the future, or calls [PendingActivation::wait],
/// does not touch COM, so it can be any executor thread, with or without COM.
///
/// The future does not depend on any particular async runtime, and it is `Send`.
/// Windows has no way to cancel an activation.
/// Dropping a [PendingActivation] before it is done only discards the result,
/// and the interface is released when the activation completes.
///
/// # Example
/// Marked `no_run` because it needs a running audio service, which a build
/// machine may not have. The behaviour is covered by the device backed tests.
/// ```no_run
/// use wasapi::{AudioClient, Direction, WasapiError};
///
/// async fn open_default_capture() -> Result<AudioClient, WasapiError> {
///     // Starts the activation on the calling thread.
///     let pending = AudioClient::new_default_device_client_nonblocking(Direction::Capture)?;
///     // Suspends the task until the activation completes.
///     pending.await
/// }
/// ```
#[must_use = "the activation result is discarded unless the PendingActivation is awaited or waited for"]
pub struct PendingActivation<T> {
    state: Arc<ActivationState<T>>,
}

impl<T> fmt::Debug for PendingActivation<T> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let slot = self.state.lock();
        f.debug_struct("PendingActivation")
            .field("completed", &(slot.result.is_some() || slot.taken))
            .finish_non_exhaustive()
    }
}

impl<T: Send + 'static> PendingActivation<T> {
    /// Start activating the interface `I` on the device with the given device interface path.
    ///
    /// A path containing a nul character is rejected with `E_INVALIDARG`,
    /// since it would otherwise be cut short at the nul.
    pub(crate) fn device_path<I: Interface + 'static>(
        path: &str,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> WasapiRes<Self> {
        if path.contains('\0') {
            return Err(windows_core::Error::from(E_INVALIDARG).into());
        }
        let path = HSTRING::from(path);
        // SAFETY: no parameters.
        unsafe { Self::start(PCWSTR(path.as_ptr()), None, None, wrap) }
    }

    /// Start activating the interface `I` on the default device of a direction,
    /// with automatic stream routing.
    pub(crate) fn default_device<I: Interface + 'static>(
        direction: Direction,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> WasapiRes<Self> {
        let class = match direction {
            Direction::Render => DEVINTERFACE_AUDIO_RENDER,
            Direction::Capture => DEVINTERFACE_AUDIO_CAPTURE,
        };
        // PWSTR is a transparent wrapper around the `*mut u16` that StringFromIID writes.
        let iid = out(|p: *mut PWSTR| unsafe { StringFromIID(&class, p.cast()) })?;
        let path = HSTRING::from(take_pwstr(iid)?);
        // SAFETY: no parameters.
        unsafe { Self::start(PCWSTR(path.as_ptr()), None, None, wrap) }
    }

    /// Start activating a process loopback capture client.
    pub(crate) fn application_loopback(
        process_id: u32,
        include_tree: bool,
        wrap: impl Fn(IAudioClient) -> T + Send + Sync + 'static,
    ) -> WasapiRes<Self> {
        let params = LoopbackParams::new(process_id, include_tree);
        let prop = ptr::from_ref(&params.prop);
        // SAFETY: the handler owns the parameters, and they live until it has been called.
        unsafe {
            Self::start(
                VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK,
                Some(prop),
                Some(params),
                wrap,
            )
        }
    }

    /// Start activating the interface `I` with `ActivateAudioInterfaceAsync`.
    ///
    /// `wrap` turns the activated interface into the wrapper.
    /// It runs on the worker thread that completes the activation.
    ///
    /// # Safety
    ///
    /// `prop` must be `None`, or point to a valid `PROPVARIANT` that,
    /// together with whatever it points to, stays alive until the activation has completed.
    unsafe fn start<I: Interface + 'static>(
        path: PCWSTR,
        prop: Option<*const PROPVARIANT>,
        params: Option<Box<LoopbackParams>>,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> WasapiRes<Self> {
        let state = Arc::new(ActivationState {
            slot: Mutex::new(ActivationSlot {
                result: None,
                taken: false,
                waker: None,
            }),
            completed: Condvar::new(),
            build: Box::new(move |interface: IUnknown| Ok(wrap(interface.cast::<I>()?))),
        });
        let handler: IActivateAudioInterfaceCompletionHandler = Handler {
            sink: state.clone(),
            _params: params,
        }
        .into();
        // Windows keeps the handler pointer until the activation completes, and COM rules
        // make it hold a reference of its own for that long.
        // So neither the handler nor the operation needs to be kept here,
        // and the parameters owned by the handler live until the activation is done.
        // The device test `pending_activation_can_be_dropped` exercises this.
        unsafe { ActivateAudioInterfaceAsync(path, &I::IID, prop, &handler)? };
        Ok(PendingActivation { state })
    }
}

impl<T> PendingActivation<T> {
    /// Block until the activation is done, and return the result.
    pub fn wait(self) -> WasapiRes<T> {
        let mut slot = self.state.lock();
        loop {
            if let Some(result) = slot.result.take() {
                slot.taken = true;
                return result;
            }
            slot = self
                .state
                .completed
                .wait(slot)
                .unwrap_or_else(PoisonError::into_inner);
        }
    }
}

impl<T> Future for PendingActivation<T> {
    type Output = WasapiRes<T>;

    /// # Panics
    ///
    /// When polled again after it has returned `Ready`.
    fn poll(self: Pin<&mut Self>, cx: &mut Context<'_>) -> Poll<Self::Output> {
        let mut slot = self.state.lock();
        if let Some(result) = slot.result.take() {
            slot.taken = true;
            return Poll::Ready(result);
        }
        assert!(!slot.taken, "PendingActivation polled after completion");
        match &mut slot.waker {
            Some(waker) => waker.clone_from(cx.waker()),
            None => slot.waker = Some(cx.waker().clone()),
        }
        Poll::Pending
    }
}
