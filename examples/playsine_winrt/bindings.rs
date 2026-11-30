#[repr(transparent)]
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct AudioDeviceRole(pub i32);
impl AudioDeviceRole {
    pub const Default: Self = Self(0);
    pub const Communications: Self = Self(1);
}
impl windows_core::imp::TypeKind for AudioDeviceRole {
    type TypeKind = windows_core::imp::CopyType;
}
impl windows_core::RuntimeType for AudioDeviceRole {
    const SIGNATURE: windows_core::imp::ConstBuffer = windows_core::imp::ConstBuffer::from_slice(
        b"enum(Windows.Media.Devices.AudioDeviceRole;i4)",
    );
    const NAME: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::from_slice(b"Windows.Media.Devices.AudioDeviceRole");
}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DefaultAudioCaptureDeviceChangedEventArgs(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DefaultAudioCaptureDeviceChangedEventArgs,
    windows_core::IUnknown,
    windows_core::IInspectable,
    IDefaultAudioDeviceChangedEventArgs
);
impl windows_core::RuntimeType for DefaultAudioCaptureDeviceChangedEventArgs {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IDefaultAudioDeviceChangedEventArgs>();
}
unsafe impl windows_core::Interface for DefaultAudioCaptureDeviceChangedEventArgs {
    type Vtable = <IDefaultAudioDeviceChangedEventArgs as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID =
        <IDefaultAudioDeviceChangedEventArgs as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DefaultAudioCaptureDeviceChangedEventArgs {
    type Target = IDefaultAudioDeviceChangedEventArgs;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DefaultAudioCaptureDeviceChangedEventArgs {
    const NAME: &'static str = "Windows.Media.Devices.DefaultAudioCaptureDeviceChangedEventArgs";
}
unsafe impl Send for DefaultAudioCaptureDeviceChangedEventArgs {}
unsafe impl Sync for DefaultAudioCaptureDeviceChangedEventArgs {}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DefaultAudioRenderDeviceChangedEventArgs(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DefaultAudioRenderDeviceChangedEventArgs,
    windows_core::IUnknown,
    windows_core::IInspectable,
    IDefaultAudioDeviceChangedEventArgs
);
impl windows_core::RuntimeType for DefaultAudioRenderDeviceChangedEventArgs {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IDefaultAudioDeviceChangedEventArgs>();
}
unsafe impl windows_core::Interface for DefaultAudioRenderDeviceChangedEventArgs {
    type Vtable = <IDefaultAudioDeviceChangedEventArgs as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID =
        <IDefaultAudioDeviceChangedEventArgs as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DefaultAudioRenderDeviceChangedEventArgs {
    type Target = IDefaultAudioDeviceChangedEventArgs;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DefaultAudioRenderDeviceChangedEventArgs {
    const NAME: &'static str = "Windows.Media.Devices.DefaultAudioRenderDeviceChangedEventArgs";
}
unsafe impl Send for DefaultAudioRenderDeviceChangedEventArgs {}
unsafe impl Sync for DefaultAudioRenderDeviceChangedEventArgs {}
#[repr(transparent)]
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct DeviceClass(pub i32);
impl DeviceClass {
    pub const All: Self = Self(0);
    pub const AudioCapture: Self = Self(1);
    pub const AudioRender: Self = Self(2);
    pub const PortableStorageDevice: Self = Self(3);
    pub const VideoCapture: Self = Self(4);
    pub const ImageScanner: Self = Self(5);
    pub const Location: Self = Self(6);
}
impl windows_core::imp::TypeKind for DeviceClass {
    type TypeKind = windows_core::imp::CopyType;
}
impl windows_core::RuntimeType for DeviceClass {
    const SIGNATURE: windows_core::imp::ConstBuffer = windows_core::imp::ConstBuffer::from_slice(
        b"enum(Windows.Devices.Enumeration.DeviceClass;i4)",
    );
    const NAME: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::from_slice(b"Windows.Devices.Enumeration.DeviceClass");
}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DeviceInformation(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DeviceInformation,
    windows_core::IUnknown,
    windows_core::IInspectable
);
impl DeviceInformation {
    pub fn CreateFromIdAsync(
        deviceid: &str,
    ) -> windows_core::Result<windows_future::IAsyncOperation<Self>> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).CreateFromIdAsync)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(deviceid)),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateFromIdAsyncAdditionalProperties<P1>(
        deviceid: &str,
        additionalproperties: P1,
    ) -> windows_core::Result<windows_future::IAsyncOperation<Self>>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
    {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).CreateFromIdAsyncAdditionalProperties)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(deviceid)),
                additionalproperties.param().abi(),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn FindAllAsync()
    -> windows_core::Result<windows_future::IAsyncOperation<DeviceInformationCollection>> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).FindAllAsync)(
                windows_core::Interface::as_raw(this),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn FindAllAsyncDeviceClass(
        deviceclass: DeviceClass,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceInformationCollection>> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).FindAllAsyncDeviceClass)(
                windows_core::Interface::as_raw(this),
                deviceclass,
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn FindAllAsyncAqsFilter(
        aqsfilter: &str,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceInformationCollection>> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).FindAllAsyncAqsFilter)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn FindAllAsyncAqsFilterAndAdditionalProperties<P1>(
        aqsfilter: &str,
        additionalproperties: P1,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceInformationCollection>>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
    {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).FindAllAsyncAqsFilterAndAdditionalProperties)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                additionalproperties.param().abi(),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateWatcher() -> windows_core::Result<DeviceWatcher> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).CreateWatcher)(
                windows_core::Interface::as_raw(this),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateWatcherDeviceClass(
        deviceclass: DeviceClass,
    ) -> windows_core::Result<DeviceWatcher> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).CreateWatcherDeviceClass)(
                windows_core::Interface::as_raw(this),
                deviceclass,
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateWatcherAqsFilter(aqsfilter: &str) -> windows_core::Result<DeviceWatcher> {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).CreateWatcherAqsFilter)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateWatcherAqsFilterAndAdditionalProperties<P1>(
        aqsfilter: &str,
        additionalproperties: P1,
    ) -> windows_core::Result<DeviceWatcher>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
    {
        Self::IDeviceInformationStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).CreateWatcherAqsFilterAndAdditionalProperties)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                additionalproperties.param().abi(),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn GetAqsFilterFromDeviceClass(deviceclass: DeviceClass) -> windows_core::Result<String> {
        Self::IDeviceInformationStatics2(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).GetAqsFilterFromDeviceClass)(
                windows_core::Interface::as_raw(this),
                deviceclass,
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        })
    }
    pub fn CreateFromIdAsyncWithKindAndAdditionalProperties<P1>(
        deviceid: &str,
        additionalproperties: P1,
        kind: DeviceInformationKind,
    ) -> windows_core::Result<windows_future::IAsyncOperation<Self>>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
    {
        Self::IDeviceInformationStatics2(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable (this) . CreateFromIdAsyncWithKindAndAdditionalProperties) (windows_core::Interface::as_raw (this) , core::mem::transmute_copy (& windows_core::HSTRING::from (deviceid)) , additionalproperties . param () . abi () , kind , & mut result__) . and_then (|| windows_core::imp::from_abi (result__))
        })
    }
    pub fn FindAllAsyncWithKindAqsFilterAndAdditionalProperties<P1>(
        aqsfilter: &str,
        additionalproperties: P1,
        kind: DeviceInformationKind,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceInformationCollection>>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
    {
        Self::IDeviceInformationStatics2(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this)
                .FindAllAsyncWithKindAqsFilterAndAdditionalProperties)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                additionalproperties.param().abi(),
                kind,
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateWatcherWithKindAqsFilterAndAdditionalProperties<P1>(
        aqsfilter: &str,
        additionalproperties: P1,
        kind: DeviceInformationKind,
    ) -> windows_core::Result<DeviceWatcher>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
    {
        Self::IDeviceInformationStatics2(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this)
                .CreateWatcherWithKindAqsFilterAndAdditionalProperties)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                additionalproperties.param().abi(),
                kind,
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateFromIdAsyncWithAdditionalPropertiesKindAndSettings<P1, P3>(
        deviceid: &str,
        additionalproperties: P1,
        kind: DeviceInformationKind,
        settings: P3,
    ) -> windows_core::Result<windows_future::IAsyncOperation<Self>>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
        P3: windows_core::Param<IDeviceEnumerationSettings>,
    {
        Self::IDeviceInformationStatics3(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this)
                .CreateFromIdAsyncWithAdditionalPropertiesKindAndSettings)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(deviceid)),
                additionalproperties.param().abi(),
                kind,
                settings.param().abi(),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn FindAllAsyncWithAqsFilterAdditionalPropertiesKindAndSettings<P1, P3>(
        aqsfilter: &str,
        additionalproperties: P1,
        kind: DeviceInformationKind,
        settings: P3,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceInformationCollection>>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
        P3: windows_core::Param<IDeviceEnumerationSettings>,
    {
        Self::IDeviceInformationStatics3(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this)
                .FindAllAsyncWithAqsFilterAdditionalPropertiesKindAndSettings)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                additionalproperties.param().abi(),
                kind,
                settings.param().abi(),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    pub fn CreateWatcherWithAqsFilterAdditionalPropertiesKindAndSettings<P1, P3>(
        aqsfilter: &str,
        additionalproperties: P1,
        kind: DeviceInformationKind,
        settings: P3,
    ) -> windows_core::Result<DeviceWatcher>
    where
        P1: windows_core::Param<windows_collections::IIterable<windows_core::HSTRING>>,
        P3: windows_core::Param<IDeviceEnumerationSettings>,
    {
        Self::IDeviceInformationStatics3(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this)
                .CreateWatcherWithAqsFilterAdditionalPropertiesKindAndSettings)(
                windows_core::Interface::as_raw(this),
                core::mem::transmute_copy(&windows_core::HSTRING::from(aqsfilter)),
                additionalproperties.param().abi(),
                kind,
                settings.param().abi(),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        })
    }
    fn IDeviceInformationStatics<
        R,
        F: FnOnce(&IDeviceInformationStatics) -> windows_core::Result<R>,
    >(
        callback: F,
    ) -> windows_core::Result<R> {
        static SHARED: windows_core::imp::FactoryCache<
            DeviceInformation,
            IDeviceInformationStatics,
        > = windows_core::imp::FactoryCache::new();
        SHARED.call(callback)
    }
    fn IDeviceInformationStatics2<
        R,
        F: FnOnce(&IDeviceInformationStatics2) -> windows_core::Result<R>,
    >(
        callback: F,
    ) -> windows_core::Result<R> {
        static SHARED: windows_core::imp::FactoryCache<
            DeviceInformation,
            IDeviceInformationStatics2,
        > = windows_core::imp::FactoryCache::new();
        SHARED.call(callback)
    }
    fn IDeviceInformationStatics3<
        R,
        F: FnOnce(&IDeviceInformationStatics3) -> windows_core::Result<R>,
    >(
        callback: F,
    ) -> windows_core::Result<R> {
        static SHARED: windows_core::imp::FactoryCache<
            DeviceInformation,
            IDeviceInformationStatics3,
        > = windows_core::imp::FactoryCache::new();
        SHARED.call(callback)
    }
}
impl windows_core::RuntimeType for DeviceInformation {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IDeviceInformation>();
}
unsafe impl windows_core::Interface for DeviceInformation {
    type Vtable = <IDeviceInformation as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID = <IDeviceInformation as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DeviceInformation {
    type Target = IDeviceInformation;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DeviceInformation {
    const NAME: &'static str = "Windows.Devices.Enumeration.DeviceInformation";
}
unsafe impl Send for DeviceInformation {}
unsafe impl Sync for DeviceInformation {}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DeviceInformationCollection(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DeviceInformationCollection,
    windows_core::IUnknown,
    windows_core::IInspectable,
    windows_collections::IVectorView<DeviceInformation>
);
impl windows_core::RuntimeType for DeviceInformationCollection {
    const SIGNATURE: windows_core::imp::ConstBuffer = windows_core::imp::ConstBuffer::for_class::<
        Self,
        windows_collections::IVectorView<DeviceInformation>,
    >();
}
unsafe impl windows_core::Interface for DeviceInformationCollection {
    type Vtable =
        <windows_collections::IVectorView<DeviceInformation> as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID =
        <windows_collections::IVectorView<DeviceInformation> as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DeviceInformationCollection {
    type Target = windows_collections::IVectorView<DeviceInformation>;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DeviceInformationCollection {
    const NAME: &'static str = "Windows.Devices.Enumeration.DeviceInformationCollection";
}
unsafe impl Send for DeviceInformationCollection {}
unsafe impl Sync for DeviceInformationCollection {}
#[repr(transparent)]
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct DeviceInformationKind(pub i32);
impl DeviceInformationKind {
    pub const Unknown: Self = Self(0);
    pub const DeviceInterface: Self = Self(1);
    pub const DeviceContainer: Self = Self(2);
    pub const Device: Self = Self(3);
    pub const DeviceInterfaceClass: Self = Self(4);
    pub const AssociationEndpoint: Self = Self(5);
    pub const AssociationEndpointContainer: Self = Self(6);
    pub const AssociationEndpointService: Self = Self(7);
    pub const DevicePanel: Self = Self(8);
    pub const AssociationEndpointProtocol: Self = Self(9);
}
impl windows_core::imp::TypeKind for DeviceInformationKind {
    type TypeKind = windows_core::imp::CopyType;
}
impl windows_core::RuntimeType for DeviceInformationKind {
    const SIGNATURE: windows_core::imp::ConstBuffer = windows_core::imp::ConstBuffer::from_slice(
        b"enum(Windows.Devices.Enumeration.DeviceInformationKind;i4)",
    );
    const NAME: windows_core::imp::ConstBuffer = windows_core::imp::ConstBuffer::from_slice(
        b"Windows.Devices.Enumeration.DeviceInformationKind",
    );
}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DeviceInformationPairing(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DeviceInformationPairing,
    windows_core::IUnknown,
    windows_core::IInspectable
);
impl windows_core::RuntimeType for DeviceInformationPairing {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IDeviceInformationPairing>();
}
unsafe impl windows_core::Interface for DeviceInformationPairing {
    type Vtable = <IDeviceInformationPairing as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID = <IDeviceInformationPairing as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DeviceInformationPairing {
    type Target = IDeviceInformationPairing;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DeviceInformationPairing {
    const NAME: &'static str = "Windows.Devices.Enumeration.DeviceInformationPairing";
}
unsafe impl Send for DeviceInformationPairing {}
unsafe impl Sync for DeviceInformationPairing {}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DeviceInformationUpdate(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DeviceInformationUpdate,
    windows_core::IUnknown,
    windows_core::IInspectable
);
impl windows_core::RuntimeType for DeviceInformationUpdate {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IDeviceInformationUpdate>();
}
unsafe impl windows_core::Interface for DeviceInformationUpdate {
    type Vtable = <IDeviceInformationUpdate as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID = <IDeviceInformationUpdate as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DeviceInformationUpdate {
    type Target = IDeviceInformationUpdate;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DeviceInformationUpdate {
    const NAME: &'static str = "Windows.Devices.Enumeration.DeviceInformationUpdate";
}
unsafe impl Send for DeviceInformationUpdate {}
unsafe impl Sync for DeviceInformationUpdate {}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DeviceThumbnail(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DeviceThumbnail,
    windows_core::IUnknown,
    windows_core::IInspectable,
    IRandomAccessStreamWithContentType
);
impl windows_core::RuntimeType for DeviceThumbnail {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IRandomAccessStreamWithContentType>();
}
unsafe impl windows_core::Interface for DeviceThumbnail {
    type Vtable = <IRandomAccessStreamWithContentType as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID =
        <IRandomAccessStreamWithContentType as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DeviceThumbnail {
    type Target = IRandomAccessStreamWithContentType;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DeviceThumbnail {
    const NAME: &'static str = "Windows.Devices.Enumeration.DeviceThumbnail";
}
unsafe impl Send for DeviceThumbnail {}
unsafe impl Sync for DeviceThumbnail {}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DeviceWatcher(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    DeviceWatcher,
    windows_core::IUnknown,
    windows_core::IInspectable
);
impl windows_core::RuntimeType for DeviceWatcher {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IDeviceWatcher>();
}
unsafe impl windows_core::Interface for DeviceWatcher {
    type Vtable = <IDeviceWatcher as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID = <IDeviceWatcher as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for DeviceWatcher {
    type Target = IDeviceWatcher;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for DeviceWatcher {
    const NAME: &'static str = "Windows.Devices.Enumeration.DeviceWatcher";
}
unsafe impl Send for DeviceWatcher {}
unsafe impl Sync for DeviceWatcher {}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct EnclosureLocation(windows_core::IUnknown);
windows_core::imp::interface_hierarchy!(
    EnclosureLocation,
    windows_core::IUnknown,
    windows_core::IInspectable
);
impl windows_core::RuntimeType for EnclosureLocation {
    const SIGNATURE: windows_core::imp::ConstBuffer =
        windows_core::imp::ConstBuffer::for_class::<Self, IEnclosureLocation>();
}
unsafe impl windows_core::Interface for EnclosureLocation {
    type Vtable = <IEnclosureLocation as windows_core::Interface>::Vtable;
    const IID: windows_core::GUID = <IEnclosureLocation as windows_core::Interface>::IID;
    const INSPECTABLE: bool = true;
}
impl core::ops::Deref for EnclosureLocation {
    type Target = IEnclosureLocation;
    fn deref(&self) -> &Self::Target {
        unsafe { core::mem::transmute(self) }
    }
}
impl windows_core::RuntimeName for EnclosureLocation {
    const NAME: &'static str = "Windows.Devices.Enumeration.EnclosureLocation";
}
unsafe impl Send for EnclosureLocation {}
unsafe impl Sync for EnclosureLocation {}
windows_core::imp::define_winrt_interface!(
    IDefaultAudioDeviceChangedEventArgs,
    IDefaultAudioDeviceChangedEventArgs_Vtbl,
    0x110f882f_1c05_4657_a18e_47c9b69f07ab
);
windows_core::imp::interface_hierarchy!(
    IDefaultAudioDeviceChangedEventArgs,
    windows_core::IUnknown,
    windows_core::IInspectable
);
#[repr(C)]
pub struct IDefaultAudioDeviceChangedEventArgs_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
windows_core::imp::define_winrt_interface!(
    IDeviceEnumerationSettings,
    IDeviceEnumerationSettings_Vtbl,
    0xf7710f66_9ff3_41c8_85eb_87f81148a30f
);
windows_core::imp::interface_hierarchy!(
    IDeviceEnumerationSettings,
    windows_core::IUnknown,
    windows_core::IInspectable
);
#[repr(C)]
pub struct IDeviceEnumerationSettings_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformation,
    IDeviceInformation_Vtbl,
    0xaba0fb95_4398_489d_8e44_e6130927011f
);
impl IDeviceInformation {
    pub fn Id(&self) -> windows_core::Result<String> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).Id)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        }
    }
    pub fn Name(&self) -> windows_core::Result<String> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).Name)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        }
    }
    pub fn IsEnabled(&self) -> windows_core::Result<bool> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).IsEnabled)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .map(|| result__)
        }
    }
    pub fn IsDefault(&self) -> windows_core::Result<bool> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).IsDefault)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .map(|| result__)
        }
    }
    pub fn EnclosureLocation(&self) -> windows_core::Result<EnclosureLocation> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).EnclosureLocation)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        }
    }
    pub fn Properties(
        &self,
    ) -> windows_core::Result<
        windows_collections::IMapView<windows_core::HSTRING, windows_core::IInspectable>,
    > {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).Properties)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        }
    }
    pub fn Update<P0>(&self, updateinfo: P0) -> windows_core::Result<()>
    where
        P0: windows_core::Param<DeviceInformationUpdate>,
    {
        unsafe {
            (windows_core::Interface::vtable(self).Update)(
                windows_core::Interface::as_raw(self),
                updateinfo.param().abi(),
            )
            .ok()
        }
    }
    pub fn GetThumbnailAsync(
        &self,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceThumbnail>> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).GetThumbnailAsync)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        }
    }
    pub fn GetGlyphThumbnailAsync(
        &self,
    ) -> windows_core::Result<windows_future::IAsyncOperation<DeviceThumbnail>> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).GetGlyphThumbnailAsync)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        }
    }
}
#[repr(C)]
pub struct IDeviceInformation_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
    pub Id: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub Name: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub IsEnabled:
        unsafe extern "system" fn(*mut core::ffi::c_void, *mut bool) -> windows_core::HRESULT,
    pub IsDefault:
        unsafe extern "system" fn(*mut core::ffi::c_void, *mut bool) -> windows_core::HRESULT,
    pub EnclosureLocation: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub Properties: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub Update: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub GetThumbnailAsync: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub GetGlyphThumbnailAsync: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformation2,
    IDeviceInformation2_Vtbl,
    0xf156a638_7997_48d9_a10c_269d46533f48
);
impl IDeviceInformation2 {
    pub fn Kind(&self) -> windows_core::Result<DeviceInformationKind> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).Kind)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .map(|| result__)
        }
    }
    pub fn Pairing(&self) -> windows_core::Result<DeviceInformationPairing> {
        unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(self).Pairing)(
                windows_core::Interface::as_raw(self),
                &mut result__,
            )
            .and_then(|| windows_core::imp::from_abi(result__))
        }
    }
}
#[repr(C)]
pub struct IDeviceInformation2_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
    pub Kind: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut DeviceInformationKind,
    ) -> windows_core::HRESULT,
    pub Pairing: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformationPairing,
    IDeviceInformationPairing_Vtbl,
    0x2c4769f5_f684_40d5_8469_e8dbaab70485
);
#[repr(C)]
pub struct IDeviceInformationPairing_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformationStatics,
    IDeviceInformationStatics_Vtbl,
    0xc17f100e_3a46_4a78_8013_769dc9b97390
);
#[repr(C)]
pub struct IDeviceInformationStatics_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
    pub CreateFromIdAsync: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub CreateFromIdAsyncAdditionalProperties: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    )
        -> windows_core::HRESULT,
    pub FindAllAsync: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub FindAllAsyncDeviceClass: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        DeviceClass,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub FindAllAsyncAqsFilter: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub FindAllAsyncAqsFilterAndAdditionalProperties:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
    pub CreateWatcher: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub CreateWatcherDeviceClass: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        DeviceClass,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub CreateWatcherAqsFilter: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub CreateWatcherAqsFilterAndAdditionalProperties:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformationStatics2,
    IDeviceInformationStatics2_Vtbl,
    0x493b4f34_a84f_45fd_9167_15d1cb1bd1f9
);
#[repr(C)]
pub struct IDeviceInformationStatics2_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
    pub GetAqsFilterFromDeviceClass: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        DeviceClass,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub CreateFromIdAsyncWithKindAndAdditionalProperties:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            DeviceInformationKind,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
    pub FindAllAsyncWithKindAqsFilterAndAdditionalProperties:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            DeviceInformationKind,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
    pub CreateWatcherWithKindAqsFilterAndAdditionalProperties:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            DeviceInformationKind,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformationStatics3,
    IDeviceInformationStatics3_Vtbl,
    0x25f06279_9364_5a6c_8a54_5d4a6d3d922a
);
#[repr(C)]
pub struct IDeviceInformationStatics3_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
    pub CreateFromIdAsyncWithAdditionalPropertiesKindAndSettings:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            DeviceInformationKind,
            *mut core::ffi::c_void,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
    pub FindAllAsyncWithAqsFilterAdditionalPropertiesKindAndSettings:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            DeviceInformationKind,
            *mut core::ffi::c_void,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
    pub CreateWatcherWithAqsFilterAdditionalPropertiesKindAndSettings:
        unsafe extern "system" fn(
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            *mut core::ffi::c_void,
            DeviceInformationKind,
            *mut core::ffi::c_void,
            *mut *mut core::ffi::c_void,
        ) -> windows_core::HRESULT,
}
windows_core::imp::define_winrt_interface!(
    IDeviceInformationUpdate,
    IDeviceInformationUpdate_Vtbl,
    0x8f315305_d972_44b7_a37e_9e822c78213b
);
#[repr(C)]
pub struct IDeviceInformationUpdate_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
windows_core::imp::define_winrt_interface!(
    IDeviceWatcher,
    IDeviceWatcher_Vtbl,
    0xc9eab97d_8f6b_4f96_a9f4_abc814e22271
);
#[repr(C)]
pub struct IDeviceWatcher_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
windows_core::imp::define_winrt_interface!(
    IEnclosureLocation,
    IEnclosureLocation_Vtbl,
    0x42340a27_5810_459c_aabb_c65e1f813ecf
);
#[repr(C)]
pub struct IEnclosureLocation_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
windows_core::imp::define_winrt_interface!(
    IMediaDeviceStatics,
    IMediaDeviceStatics_Vtbl,
    0xaa2d9a40_909f_4bba_bf8b_0c0d296f14f0
);
#[repr(C)]
pub struct IMediaDeviceStatics_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
    pub GetAudioCaptureSelector: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub GetAudioRenderSelector: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub GetVideoCaptureSelector: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub GetDefaultAudioCaptureId: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        AudioDeviceRole,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub GetDefaultAudioRenderId: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        AudioDeviceRole,
        *mut *mut core::ffi::c_void,
    ) -> windows_core::HRESULT,
    pub DefaultAudioCaptureDeviceChanged: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut i64,
    ) -> windows_core::HRESULT,
    pub RemoveDefaultAudioCaptureDeviceChanged:
        unsafe extern "system" fn(*mut core::ffi::c_void, i64) -> windows_core::HRESULT,
    pub DefaultAudioRenderDeviceChanged: unsafe extern "system" fn(
        *mut core::ffi::c_void,
        *mut core::ffi::c_void,
        *mut i64,
    ) -> windows_core::HRESULT,
    pub RemoveDefaultAudioRenderDeviceChanged:
        unsafe extern "system" fn(*mut core::ffi::c_void, i64) -> windows_core::HRESULT,
}
windows_core::imp::define_winrt_interface!(
    IRandomAccessStreamWithContentType,
    IRandomAccessStreamWithContentType_Vtbl,
    0xcc254827_4b3d_438f_9232_10c76bc7e038
);
windows_core::imp::interface_hierarchy!(
    IRandomAccessStreamWithContentType,
    windows_core::IUnknown,
    windows_core::IInspectable
);
#[repr(C)]
pub struct IRandomAccessStreamWithContentType_Vtbl {
    pub base__: windows_core::IInspectable_Vtbl,
}
pub struct MediaDevice;
impl MediaDevice {
    pub fn GetAudioCaptureSelector() -> windows_core::Result<String> {
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).GetAudioCaptureSelector)(
                windows_core::Interface::as_raw(this),
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        })
    }
    pub fn GetAudioRenderSelector() -> windows_core::Result<String> {
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).GetAudioRenderSelector)(
                windows_core::Interface::as_raw(this),
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        })
    }
    pub fn GetVideoCaptureSelector() -> windows_core::Result<String> {
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).GetVideoCaptureSelector)(
                windows_core::Interface::as_raw(this),
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        })
    }
    pub fn GetDefaultAudioCaptureId(role: AudioDeviceRole) -> windows_core::Result<String> {
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).GetDefaultAudioCaptureId)(
                windows_core::Interface::as_raw(this),
                role,
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        })
    }
    pub fn GetDefaultAudioRenderId(role: AudioDeviceRole) -> windows_core::Result<String> {
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            (windows_core::Interface::vtable(this).GetDefaultAudioRenderId)(
                windows_core::Interface::as_raw(this),
                role,
                &mut result__,
            )
            .map(|| {
                let hstring: windows_core::HSTRING = core::mem::transmute(result__);
                hstring.to_string_lossy()
            })
        })
    }
    pub fn DefaultAudioCaptureDeviceChanged<F>(
        handler: F,
    ) -> windows_core::Result<windows_core::EventRevoker>
    where
        F: Fn(
                windows_core::Ref<windows_core::IInspectable>,
                windows_core::Ref<DefaultAudioCaptureDeviceChangedEventArgs>,
            ) + Send
            + Sync
            + 'static,
    {
        let handler: TypedEventHandler<
            windows_core::IInspectable,
            DefaultAudioCaptureDeviceChangedEventArgs,
        > = {
            let com = windows_core::imp::DelegateBox::<
                TypedEventHandler<
                    windows_core::IInspectable,
                    DefaultAudioCaptureDeviceChangedEventArgs,
                >,
                F,
            >::new(
                &TypedEventHandlerBox::<
                    windows_core::IInspectable,
                    DefaultAudioCaptureDeviceChangedEventArgs,
                    F,
                >::VTABLE,
                handler,
            );
            unsafe { core::mem::transmute(windows_core::imp::box_new(com)) }
        };
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            let token__ = (windows_core::Interface::vtable(this).DefaultAudioCaptureDeviceChanged)(
                windows_core::Interface::as_raw(this),
                windows_core::Interface::as_raw(&handler),
                &mut result__,
            )
            .map(|| result__)?;
            Ok(windows_core::EventRevoker::new(
                this.clone(),
                token__,
                windows_core::Interface::vtable(this).RemoveDefaultAudioCaptureDeviceChanged,
            ))
        })
    }
    pub fn DefaultAudioRenderDeviceChanged<F>(
        handler: F,
    ) -> windows_core::Result<windows_core::EventRevoker>
    where
        F: Fn(
                windows_core::Ref<windows_core::IInspectable>,
                windows_core::Ref<DefaultAudioRenderDeviceChangedEventArgs>,
            ) + Send
            + Sync
            + 'static,
    {
        let handler: TypedEventHandler<
            windows_core::IInspectable,
            DefaultAudioRenderDeviceChangedEventArgs,
        > = {
            let com = windows_core::imp::DelegateBox::<
                TypedEventHandler<
                    windows_core::IInspectable,
                    DefaultAudioRenderDeviceChangedEventArgs,
                >,
                F,
            >::new(
                &TypedEventHandlerBox::<
                    windows_core::IInspectable,
                    DefaultAudioRenderDeviceChangedEventArgs,
                    F,
                >::VTABLE,
                handler,
            );
            unsafe { core::mem::transmute(windows_core::imp::box_new(com)) }
        };
        Self::IMediaDeviceStatics(|this| unsafe {
            let mut result__ = core::mem::zeroed();
            let token__ = (windows_core::Interface::vtable(this).DefaultAudioRenderDeviceChanged)(
                windows_core::Interface::as_raw(this),
                windows_core::Interface::as_raw(&handler),
                &mut result__,
            )
            .map(|| result__)?;
            Ok(windows_core::EventRevoker::new(
                this.clone(),
                token__,
                windows_core::Interface::vtable(this).RemoveDefaultAudioRenderDeviceChanged,
            ))
        })
    }
    fn IMediaDeviceStatics<R, F: FnOnce(&IMediaDeviceStatics) -> windows_core::Result<R>>(
        callback: F,
    ) -> windows_core::Result<R> {
        static SHARED: windows_core::imp::FactoryCache<MediaDevice, IMediaDeviceStatics> =
            windows_core::imp::FactoryCache::new();
        SHARED.call(callback)
    }
}
impl windows_core::RuntimeName for MediaDevice {
    const NAME: &'static str = "Windows.Media.Devices.MediaDevice";
}
#[repr(transparent)]
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct TypedEventHandler<TSender, TResult>(
    windows_core::IUnknown,
    core::marker::PhantomData<TSender>,
    core::marker::PhantomData<TResult>,
)
where
    TSender: windows_core::RuntimeType + 'static,
    TResult: windows_core::RuntimeType + 'static;
unsafe impl<
    TSender: windows_core::RuntimeType + 'static,
    TResult: windows_core::RuntimeType + 'static,
> windows_core::Interface for TypedEventHandler<TSender, TResult>
{
    type Vtable = TypedEventHandler_Vtbl<TSender, TResult>;
    const IID: windows_core::GUID =
        windows_core::GUID::from_signature(<Self as windows_core::RuntimeType>::SIGNATURE);
}
impl<TSender: windows_core::RuntimeType + 'static, TResult: windows_core::RuntimeType + 'static>
    windows_core::RuntimeType for TypedEventHandler<TSender, TResult>
{
    const SIGNATURE: windows_core::imp::ConstBuffer = windows_core::imp::ConstBuffer::new()
        .push_slice(b"pinterface({9de1c534-6ae1-11e0-84e1-18a905bcc53f}")
        .push_slice(b";")
        .push_other(TSender::SIGNATURE)
        .push_slice(b";")
        .push_other(TResult::SIGNATURE)
        .push_slice(b")");
}
#[repr(C)]
pub struct TypedEventHandler_Vtbl<TSender, TResult>
where
    TSender: windows_core::RuntimeType + 'static,
    TResult: windows_core::RuntimeType + 'static,
{
    base__: windows_core::IUnknown_Vtbl,
    Invoke: unsafe extern "system" fn(
        this: *mut core::ffi::c_void,
        sender: windows_core::imp::AbiType<TSender>,
        args: windows_core::imp::AbiType<TResult>,
    ) -> windows_core::HRESULT,
    TSender: core::marker::PhantomData<TSender>,
    TResult: core::marker::PhantomData<TResult>,
}
struct TypedEventHandlerBox<
    TSender,
    TResult,
    F: Fn(windows_core::Ref<TSender>, windows_core::Ref<TResult>) + Send + Sync + 'static,
>(core::marker::PhantomData<(TSender, TResult, fn() -> F)>)
where
    TSender: windows_core::RuntimeType + 'static,
    TResult: windows_core::RuntimeType + 'static;
impl<
    TSender: windows_core::RuntimeType + 'static,
    TResult: windows_core::RuntimeType + 'static,
    F: Fn(windows_core::Ref<TSender>, windows_core::Ref<TResult>) + Send + Sync + 'static,
> TypedEventHandlerBox<TSender, TResult, F>
{
    const VTABLE : TypedEventHandler_Vtbl < TSender , TResult , > = TypedEventHandler_Vtbl::< TSender , TResult , > { base__ : windows_core::IUnknown_Vtbl { QueryInterface : windows_core::imp::DelegateBox::< TypedEventHandler < TSender , TResult > , F >::QueryInterface , AddRef : windows_core::imp::DelegateBox::< TypedEventHandler < TSender , TResult > , F >::AddRef , Release : windows_core::imp::DelegateBox::< TypedEventHandler < TSender , TResult > , F >::Release , } , Invoke : Self::Invoke , TSender : core::marker::PhantomData::< TSender > , TResult : core::marker::PhantomData::< TResult > } ;
    unsafe extern "system" fn Invoke(
        this: *mut core::ffi::c_void,
        sender: windows_core::imp::AbiType<TSender>,
        args: windows_core::imp::AbiType<TResult>,
    ) -> windows_core::HRESULT {
        unsafe {
            let this = &*(this as *mut *mut core::ffi::c_void
                as *mut windows_core::imp::DelegateBox<TypedEventHandler<TSender, TResult>, F>);
            (this.invoke)(
                core::mem::transmute_copy(&sender),
                core::mem::transmute_copy(&args),
            );
            windows_core::HRESULT(0)
        }
    }
}
