//! Activation through `ActivateAudioInterfaceAsync`, and the [PendingActivation] it gives.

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
use std::mem::{self, ManuallyDrop, size_of};
use std::pin::Pin;
use std::ptr;
use std::sync::{Arc, Condvar, Mutex, MutexGuard, PoisonError};
use std::task::{Context, Poll, Waker};
use windows_core::{HRESULT, HSTRING, IUnknown, Interface, PCWSTR, PWSTR, Ref, implement};

/// The activation parameters of a process loopback client.
///
/// The `PROPVARIANT` points at the parameters next to it, so this lives in a `Box`.
/// The completion handler owns the box, since Windows does not say how long it reads it.
struct LoopbackParams {
    params: AUDIOCLIENT_ACTIVATION_PARAMS,
    prop: PROPVARIANT,
}

// SAFETY:
// The only pointer inside is the one in `prop`, and it points into the same box.
// Nothing touches the fields once the box is built, apart from Windows during the activation.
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

/// Where the completion handler leaves the result for the [PendingActivation].
enum Slot<T> {
    /// Not done yet, with the waker of the last poll.
    Pending(Option<Waker>),
    Ready(WasapiRes<T>),
    /// The result has been handed out.
    Taken,
}

impl<T> Slot<T> {
    /// Take the result if it is there.
    fn take(&mut self) -> Option<WasapiRes<T>> {
        match mem::replace(self, Slot::Taken) {
            Slot::Ready(result) => Some(result),
            Slot::Taken => panic!("PendingActivation polled after it returned its result"),
            pending => {
                *self = pending;
                None
            }
        }
    }
}

struct Shared<T> {
    slot: Mutex<Slot<T>>,
    done: Condvar,
}

impl<T> Shared<T> {
    /// Lock the slot, also when poisoned, since the completion handler must not panic.
    fn lock(&self) -> MutexGuard<'_, Slot<T>> {
        self.slot.lock().unwrap_or_else(PoisonError::into_inner)
    }

    fn complete(&self, result: WasapiRes<T>) {
        let waker = match mem::replace(&mut *self.lock(), Slot::Ready(result)) {
            Slot::Pending(waker) => waker,
            _ => None,
        };
        self.done.notify_all();
        if let Some(waker) = waker {
            waker.wake();
        }
    }
}

#[implement(IActivateAudioInterfaceCompletionHandler)]
struct Handler {
    complete: Box<dyn Fn(windows_core::Result<IUnknown>) + Send + Sync>,
    _params: Option<Box<LoopbackParams>>,
}

impl IActivateAudioInterfaceCompletionHandler_Impl for Handler_Impl {
    fn ActivateCompleted(&self, operation: Ref<IActivateAudioInterfaceAsyncOperation>) -> HRESULT {
        // This runs on an MTA worker thread, so the result is fetched here,
        // and whoever polls or joins never needs COM.
        let interface = (|| {
            let mut interface = None;
            let mut result = HRESULT::default();
            unsafe {
                operation
                    .ok()?
                    .GetActivateResult(&mut result, &mut interface)
            }
            .ok()?;
            result.ok()?;
            interface.ok_or_else(|| E_POINTER.into())
        })();
        (self.complete)(interface);
        S_OK
    }
}

/// An activation through
/// [ActivateAudioInterfaceAsync](https://learn.microsoft.com/en-us/windows/win32/api/mmdeviceapi/nf-mmdeviceapi-activateaudiointerfaceasync)
/// that has been started.
///
/// Get the result with `.await`, or block for it with [PendingActivation::join].
///
/// The activation is started on the thread that calls the constructor,
/// so that thread must have COM initialised.
/// The result is collected on the worker thread that Windows completes the activation on,
/// so the thread that polls or joins needs no COM.
/// The future works with any async runtime, and is `Send`.
///
/// Errors from starting the activation are returned by the first poll or join.
/// Dropping a [PendingActivation] does not cancel the activation, it only discards the result.
///
/// # Example
/// ```no_run
/// use wasapi::{AudioClient, Direction, WasapiError};
///
/// async fn open_default_capture() -> Result<AudioClient, WasapiError> {
///     AudioClient::new_default_device_client(Direction::Capture).await
/// }
/// ```
#[must_use = "the activation result is discarded unless it is awaited or joined"]
pub struct PendingActivation<T> {
    shared: Arc<Shared<T>>,
}

impl<T> fmt::Debug for PendingActivation<T> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("PendingActivation").finish_non_exhaustive()
    }
}

impl<T: Send + 'static> PendingActivation<T> {
    /// Activate the interface `I` on the device with the given device interface path.
    ///
    /// A path containing a nul is rejected with `E_INVALIDARG`, rather than cut short.
    pub(crate) fn device_path<I: Interface>(
        path: &str,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> Self {
        let path = if path.contains('\0') {
            Err(windows_core::Error::from(E_INVALIDARG).into())
        } else {
            Ok(HSTRING::from(path))
        };
        Self::on_path(path, wrap)
    }

    /// Activate the interface `I` on the default device of a direction,
    /// with automatic stream routing.
    pub(crate) fn default_device<I: Interface>(
        direction: Direction,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> Self {
        let class = match direction {
            Direction::Render => DEVINTERFACE_AUDIO_RENDER,
            Direction::Capture => DEVINTERFACE_AUDIO_CAPTURE,
        };
        // PWSTR is a transparent wrapper around the `*mut u16` that StringFromIID writes.
        let path = out(|p: *mut PWSTR| unsafe { StringFromIID(&class, p.cast()) })
            .map_err(WasapiError::from)
            .and_then(take_pwstr)
            .map(HSTRING::from);
        Self::on_path(path, wrap)
    }

    /// Activate a process loopback capture client.
    pub(crate) fn application_loopback(
        process_id: u32,
        include_tree: bool,
        wrap: impl Fn(IAudioClient) -> T + Send + Sync + 'static,
    ) -> Self {
        let params = LoopbackParams::new(process_id, include_tree);
        let prop = ptr::from_ref(&params.prop);
        // SAFETY: the handler owns the parameters, and keeps them until it is released.
        unsafe {
            Self::start(
                VIRTUAL_AUDIO_DEVICE_PROCESS_LOOPBACK,
                Some(prop),
                Some(params),
                wrap,
            )
        }
    }

    fn on_path<I: Interface>(
        path: WasapiRes<HSTRING>,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> Self {
        match path {
            // SAFETY: no parameters.
            Ok(path) => unsafe { Self::start(PCWSTR(path.as_ptr()), None, None, wrap) },
            Err(e) => Self::new(Slot::Ready(Err(e))),
        }
    }

    fn new(slot: Slot<T>) -> Self {
        PendingActivation {
            shared: Arc::new(Shared {
                slot: Mutex::new(slot),
                done: Condvar::new(),
            }),
        }
    }

    /// Start activating the interface `I`, which `wrap` turns into `T` on completion.
    ///
    /// # Safety
    ///
    /// `prop` must be `None`, or point to a valid `PROPVARIANT` that,
    /// together with whatever it points to, stays alive until the activation has completed.
    unsafe fn start<I: Interface>(
        path: PCWSTR,
        prop: Option<*const PROPVARIANT>,
        params: Option<Box<LoopbackParams>>,
        wrap: impl Fn(I) -> T + Send + Sync + 'static,
    ) -> Self {
        let pending = Self::new(Slot::Pending(None));
        let shared = pending.shared.clone();
        let handler: IActivateAudioInterfaceCompletionHandler = Handler {
            complete: Box::new(move |interface| {
                let result = interface.and_then(|i| i.cast::<I>()).map(&wrap);
                shared.complete(result.map_err(WasapiError::from));
            }),
            _params: params,
        }
        .into();
        // Windows holds a reference to the handler until the activation completes,
        // so neither the handler nor the operation needs to be kept here.
        if let Err(e) = unsafe { ActivateAudioInterfaceAsync(path, &I::IID, prop, &handler) } {
            *pending.shared.lock() = Slot::Ready(Err(e.into()));
        }
        pending
    }
}

impl<T> PendingActivation<T> {
    /// Block until the activation is done, and return the result.
    pub fn join(self) -> WasapiRes<T> {
        let mut slot = self.shared.lock();
        loop {
            if let Some(result) = slot.take() {
                return result;
            }
            slot = self
                .shared
                .done
                .wait(slot)
                .unwrap_or_else(PoisonError::into_inner);
        }
    }
}

impl<T> Future for PendingActivation<T> {
    type Output = WasapiRes<T>;

    fn poll(self: Pin<&mut Self>, cx: &mut Context<'_>) -> Poll<Self::Output> {
        let mut slot = self.shared.lock();
        match slot.take() {
            Some(result) => Poll::Ready(result),
            None => {
                *slot = Slot::Pending(Some(cx.waker().clone()));
                Poll::Pending
            }
        }
    }
}
