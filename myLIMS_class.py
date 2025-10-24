from pydantic import BaseModel, field_validator
from datetime import datetime, date
from decimal import Decimal
from typing import Optional, List

from typing import Generic, TypeVar, List, Optional
from pydantic import BaseModel

T = TypeVar("T")

class PageResult(BaseModel, Generic[T]):
    Result: List[T]              # lista de objetos del tipo T
    Skip: Optional[int] = None   # número de registros adelantados
    Count: int                   # registros en esta página
    TotalCount: int              # total de registros que cumplen el criterio

class SampleInfoInsert(BaseModel):
    InfoId:	                    int	
    DisplayValue:               Optional[str]	
    Attribute:                  str	
    InfoGroupId:                int	
	
    ValueEquipmentId:	        Optional[int]	
    ValueAccountId:	            Optional[int]	
    ValueConsumableMovementId:  Optional[int]	
    ValueFileId:                Optional[int]	
    Inherit:                    Optional[bool]	
    Inherited:                  Optional[bool]	
    RequiredValue:              Optional[bool]

class SampleAnalysisInsert(BaseModel):
    MethodId:	            Optional[int]	
    AnalysisGroupId:	    Optional[int]	
    InfoId:	                Optional[int]	
    MeasurementUnitId:      Optional[int]	
    
    # Valida todos los campos de tipo int
    @field_validator('MethodId', 'AnalysisGroupId', 'InfoId', 'MeasurementUnitId', mode='before')
    
    def convert_to_int(cls, v):
        input(f"{type(v)} - {v}")

        if v is None: return v
        
        if isinstance(v, str):
            if v.strip().isdigit():  # valida que sea un número entero en str
                return int(v)
            else:
                raise ValueError(f"Valor inválido: '{v}' no es un entero válido.")
        elif isinstance(v, (int, float)):
            return int(v)
        else:
            raise TypeError(f"Tipo inválido: {type(v)} para un campo entero.")


class SampleSpecificationInsert(BaseModel):
    SpecificationId:        Optional[int]	

class Sample(BaseModel):
    Identification:         str	
    ControlIdentification:  Optional[str]	
    TakenDateTime:          Optional[date]	
    SampleTypeId:           int	
    ServiceCenterId:        int	
    CollectionPointId:      Optional[int]	
    PriceListId:            int	
    ConclusionTime:         Optional[int]	
    ConclusionTimeFixed:    bool	
    AccountId:              int	
    RelatedAccountId:       Optional[int]	
    SampleReasonId:         Optional[int]	
    ReferenceKey:           Optional[str]	
    SyncPortal:             bool	
    Latitude:               Optional[float]
    Altitude:               Optional[float]
    Longitude:              Optional[float]
    groupId:                Optional[int]	
    UpdateTermAndPrice:     bool
    Infos:                  List[SampleInfoInsert]
    Analyses:               List[SampleAnalysisInsert]
    Specifications:         SampleSpecificationInsert

class User(BaseModel):
    Active: bool
    Id: int
    Identification: str
    Email: Optional[str] = None

class ServiceCenter(BaseModel):
    Active: bool
    Id: int
    Identification: str

class AccountTypeBasic(BaseModel):
    Active: bool
    RequireRegistryNumber: bool
    AccountTypeRegistryTypeId: Optional[int] = None
    Id: int
    Identification: str

class PriceListBasic(BaseModel):
    Active: bool
    Expire: Optional[datetime] = None
    ConsiderServiceCenterPriceListFromSampleOrWork: bool
    Id: int
    Identification: str

class AccountBasic(BaseModel):
    Complement: Optional[str] = None
    ReferenceKey: Optional[str] = None
    AccountType: AccountTypeBasic
    PriceList: Optional[PriceListBasic] = None
    Active: bool
    RelatedAccountRequired: bool
    RegistryNumber: Optional[str] = None
    CultureId: Optional[str] = None
    Id: int
    Identification: str

class CountryBasic(BaseModel):
    Id: int
    Identification: str
    ShortName: str

class StateBasic(BaseModel):
    Id: int
    Identification: str
    ShortName: str
    Country: CountryBasic

class CityBasic(BaseModel):
    Id: int
    Identification: str
    State: StateBasic

class SampleReasonBasic(BaseModel):
    Active: bool
    Id: int
    Identification: str

class CollectionPointClassBasic(BaseModel):
    Id: int
    Identification: str

class CollectionPointBasic(BaseModel):
    Active: bool
    Address1: str
    ZipCode: str
    District: str
    Latitude: Decimal
    Longitude: Decimal
    Altitude: Decimal
    Route: str
    Sequence: int
    Priority: bool
    UnrestrictedAccessServiceCenter: bool
    Account: 'AccountIdentification'
    Country: CountryBasic
    State: StateBasic
    City: CityBasic
    SampleReason: SampleReasonBasic
    CollectionPointClass: CollectionPointClassBasic
    Id: int
    Identification: str

class AccountIdentification(BaseModel):
    Id: int
    Identification: str

class InfoTypeBasic(BaseModel):
    Id: int
    Identification: str

class MeasurementUnitBasic(BaseModel):
    Description: str
    Id: int
    Identification: str

class ConsumableTypeIdentification(BaseModel):
    Id: int
    Identification: str

class InfoOptionBasic(BaseModel):
    Id: int
    InfoId: int
    InfoType: InfoTypeBasic
    MeasurementUnit: MeasurementUnitBasic
    ForceScale: int
    ForceSignifDigits: int
    DisplayValue: str

class InfoBasic(BaseModel):
    InfoTypeId: int
    InfoType: InfoTypeBasic
    Active: bool
    MeasurementUnit: MeasurementUnitBasic
    ForceScale: int
    ForceSignifDigits: int
    ReadOnlyValue: bool
    EquipmentTypeId: int
    AccountTypeId: int
    AllowAnyValue: bool
    AllowText: bool
    ConsumableTypeId: int
    ConsumableType: ConsumableTypeIdentification
    Options: List[InfoOptionBasic]
    DLLFileId: int
    Custom01: str
    Custom02: str
    Custom03: str
    Custom04: str
    Id: int
    Identification: str

class InfoIdentification(BaseModel):
    Id: int
    Identification: str


class ServiceCenterBasic(BaseModel):
    Active: bool
    PriceList: Optional[PriceListBasic] = None
    Id: int
    Identification: str

class SampleConclusionBasic(BaseModel):
    Active: bool
    Id: int
    Identification: str

class SampleBasic(BaseModel):
    Id: int
    Identification: str
    ControlIdentification: str
    ControlNumber: str
    ReferenceKey: Optional[str] = None
    Prefix: str
    GroupId: int
    Number: int
    Year: int
    SubNumber: int
    Revision: int
    Active: bool
    SyncPortal: bool
    Received: bool
    Finalized: bool
    Published: bool
    Reviewed: bool
    Conclusion: date
    TakenDateTime: date
    ReceivedTime: date
    FinalizedTime: date
    PublishedTime: date
    ReviewedTime: date
    ExpectedCollectionTime: date
    ReferenceSampleId: Optional[int] = None
    ReferenceSample: Optional['SampleBasic'] = None
    ConclusionTime: Optional[int] = None 
    ConclusionTimeFixed: bool
    QCTestsControlSample: List['QCTestControlSampleBasic']
    ServiceCenter: 'ServiceCenterBasic'
    SampleConclusion: Optional[SampleConclusionBasic] = None
    PriceList: Optional[PriceListBasic] = None
    SampleReason: SampleReasonBasic
    CurrentStatus: 'SampleStatusHistoryBasic'
    SampleType: 'SampleTypeBasic'
    CollectionPointId: int
    CollectionPoint: CollectionPointBasic
    Account: AccountBasic
    RelatedAccount: Optional[AccountBasic] = None
    SampleWorks: List['SampleWorkBasic']
    CustomInfo: 'SampleCustomInfo'
    TotalPrice: Decimal
    TotalPriceBusinessUnit: Decimal

class QCTestBasic2(BaseModel):
    Id: int
    Number: int
    Year: int
    ControlNumber: str
    QCRoutineBatchId: int
class PageResultOfSampleBasic(BaseModel):
    Count: int
    TotalCount: int
    Result: Optional[SampleBasic] = None

class QCTestControlSampleBasic(BaseModel):
    Id: int
    QCTest: QCTestBasic2
    Sample: SampleBasic


class SampleCustomInfo(BaseModel):
    DisplayValue: str
    InfoTypeId: int
    ForceScale: int
    ForceSignifDigits: int
    ValueDateTime: date

class SampleStatusBasic(BaseModel):
    Id: int
    Identification: str
    BeforeReceive: bool
    AfterPublish: bool
    PortalSampleStatus: bool

class ServiceAreaBasic(BaseModel):
    ServiceCenter: ServiceCenterBasic
    ExtraTime: int
    ExternalServiceArea: bool
    Active: bool
    Id: int
    Identification: str

class LicenseGroupBasic(BaseModel):
    Id: int
    Identification: str
    UserReadOnlyAccessCount: int
    UserEditableAccessCount: int

class UserBasic(BaseModel):
    Active: bool
    CultureId: Optional[str] = None
    Login: Optional[str] = None
    Email: Optional[str] = None
    ServiceCenter: Optional[ServiceCenterBasic] = None
    ServiceArea: Optional[ServiceAreaBasic] = None
    Account: Optional[AccountBasic] = None
    SignatureCertFileId: Optional[int] = None
    LicenseGroup: Optional[LicenseGroupBasic] = None
    ReadOnlyAccess: Optional[bool] = None
    Reserved: Optional[bool] = None
    ServiceAreaId: Optional[int] = None
    ExternalUser: Optional[str] = None
    Id: int
    Identification: str

class SampleStatusHistoryBasic(BaseModel):
    Id: int
    SampleStatus: SampleStatusBasic
    EditionUser: UserBasic
    EditionDateTime: Optional[datetime] = None

class SampleTypeBasic(BaseModel):
    Id: int
    Identification: str

class SampleDetail(BaseModel):
    Id: int
    Identification: str
    ControlIdentification: Optional[str] = None
    ControlNumber: Optional[str] = None
    ReferenceKey: Optional[str] = None
    Prefix: Optional[str] = None
    GroupId: int
    Number: int
    Year: int
    SubNumber: int
    Revision: int
    StatusWarning: Optional[str] = None
    EditionUser: Optional[UserBasic] = None
    PriceUpdateUser: Optional[UserBasic] = None
    ActivationUser: Optional[UserBasic] = None
    PriceUpdateDateTime: Optional[datetime] = None
    EditionDateTime: Optional[datetime] = None
    ActivationDateTime: Optional[datetime] = None
    Active: bool
    SyncPortal: bool
    Received: bool
    Finalized: bool
    Published: bool
    Reviewed: bool
    Conclusion: Optional[datetime] = None
    TakenDateTime: Optional[datetime] = None
    ReceivedTime: Optional[datetime] = None
    FinalizedTime: Optional[datetime] = None
    PublishedTime: Optional[datetime] = None
    ReviewedTime: Optional[datetime] = None
    ExpectedCollectionTime: Optional[datetime] = None
    ReferenceSampleId: Optional[int] = None
    ReferenceSample: Optional[SampleBasic] = None
    ConclusionTime: Optional[int] = None
    ConclusionTimeFixed: bool
    QCTestsControlSample: Optional[List[QCTestControlSampleBasic]] = None
    ServiceCenter: ServiceCenterBasic
    SampleConclusion: Optional[SampleConclusionBasic] = None
    PriceList: Optional[PriceListBasic] = None
    SampleReason: SampleReasonBasic
    CurrentStatus: SampleStatusHistoryBasic
    SampleType: SampleTypeBasic
    CollectionPointId: Optional[int] = None
    CollectionPoint: Optional[CollectionPointBasic] = None
    Account: AccountBasic
    RelatedAccount: Optional[AccountBasic] = None
    SampleWorks: Optional[List['SampleWorkBasic']] = None
    CustomInfo: Optional[SampleCustomInfo] = None
    TotalPrice: Optional[Decimal] = None
    TotalPriceBusinessUnit: Optional[Decimal] = None

class WorkBasic(BaseModel):
    Id: int
    ControlNumber: str
    Number: int
    Year: int
    Identification: str
    Active: bool
    ReferenceKey: Optional[str] = None
    Confidential: bool
    Finished: bool
    WorkType: 'WorkTypeBasic'
    Account: AccountBasic
    RelatedAccount: Optional[AccountBasic] = None
    OwnerUser: UserBasic
    CurrentWorkFlow: 'WorkFlowBasic'
    Priority: 'PriorityBasic'
    ServiceCenter: ServiceCenterBasic
    WorkConclusion: 'WorkConclusionBasic'
    WorkClass: 'WorkClassBasic'
    WorkSubClass: 'WorkSubclassBasic'

class SampleWorkBasic(BaseModel):
    Id: int
    Work: WorkBasic

class WorkClassBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class WorkConclusionBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class WorkFlowStepBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class WorkFlowBasic(BaseModel):
    Id: int
    WorkFlowStepFrom: WorkFlowStepBasic
    WorkFlowStepTo: WorkFlowStepBasic
    ResponsibleUser: UserBasic
    ResponsibleServiceArea: ServiceAreaBasic
    Conclusion: date
    Execution: date
    EstimatedWork: Decimal
    AllowSamples: bool
    SampleStatus: SampleStatusBasic
    Returned: bool
    CreateDateTime: date
    ExecuteDateTime: date

class PriorityBasic(BaseModel):
    Id: int
    Identification: str

class WorkSubclassBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class WorkTypeSectionConfigBasic(BaseModel):
    SectionId: int
    Order: int
    Visible: bool

class WorkTypeBasic(BaseModel):
    Id: int
    MasterId: int
    Identification: str
    Active: bool
    Confidential: bool
    LastVersion: bool
    Version: int
    Prefix: str
    SectionConfigs: List[WorkTypeSectionConfigBasic]

class AnalysisGroupBasic(BaseModel):
    Active: bool
    KeepLink: bool
    ControlPlan: bool
    Id: int
    Identification: str

class CalcEngineTypeBasic(BaseModel):
    Id: int
    Identification: str

class CurrencyBasic(BaseModel):
    Id: int
    CurrencyCode: str

class CurrencyDetail(BaseModel):
    Id: int
    CurrencyCode: str

class EmailConfigIdentification(BaseModel):
    Id: int
    Identification: str

class EntityIdentification(BaseModel):
    Id: int
    Identification: str

class EquipmentTypeBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class EquipmentBasic(BaseModel):
    EquipmentType: EquipmentTypeBasic
    Active: bool
    AvailableSchedule: bool
    Id: int
    Identification: str

class MailingListIdentification(BaseModel):
    Id: int
    Identification: str

class MethodAnalysisTypeBasic(BaseModel):
    Id: int
    Identification: str

class MethodStatusBehaviorBasic(BaseModel):
    Id: int
    Identification: str

class MethodStatusBasic(BaseModel):
    Active: bool
    MethodStatusBehaviorId: int
    MethodStatusBehavior: MethodStatusBehaviorBasic
    Id: int
    Identification: str

class MethodStatusIdentification(BaseModel):
    Id: int
    Identification: str

class MethodMasterBasic(BaseModel):
    Active: bool
    Id: int
    Identification: str

class MethodTypeFlowStatusBasic(BaseModel):
    Id: int
    MethodStatusFrom: MethodStatusBasic
    MethodStatusTo: MethodStatusBasic
    MinTimeLimit: Decimal
    MaxTimeLimit: Decimal
    ExecutionDeadline: Decimal
    BeforeReceive: bool
    ManualInitialDate: bool
    Default: bool
    Offline: bool

class MethodTypeBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool
    RequiredMethodReferenceMethod: bool
    FlowStatus: List[MethodTypeFlowStatusBasic]

class MethodBasic(BaseModel):
    MasterId: int
    Version: int
    LastVersion: bool
    QCRoutineBatchIds: List[int]
    Active: bool
    Duration: Decimal
    AvailableSchedule: bool
    Master: MethodMasterBasic
    MethodType: MethodTypeBasic
    CalcEngineType: CalcEngineTypeBasic
    Id: int
    Identification: str

class MultiCurrencyConfigCurrencyIdIdentification(BaseModel):
    Id: int
    Identification: str

class PriceItemTypeBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class PriceItemBasic(BaseModel):
    PriceItemType: PriceItemTypeBasic
    Price: Decimal
    Bill: bool
    Active: bool
    EditionUser: 'UserBasic'
    MultiCurrencyConfigCurrencyId: int
    MultiCurrencyConfigCurrency: MultiCurrencyConfigCurrencyIdIdentification
    Id: int
    Identification: str

class PriorityBasic(BaseModel):
    Active: bool
    Id: int
    Identification: str

class QCRoutineBatchBasic(BaseModel):
    Id: int
    Identification: str

class QCTestBasic(BaseModel):
    Id: int
    Number: int
    Year: int
    ControlNumber: str
    TaskCountLimit: int
    TaskCount: int
    QCRoutineBatchId: int
    QCRoutineBatch: QCRoutineBatchBasic
    Equipment: EquipmentBasic
    Started: date
    Expires: date
    AllRequiredControlSamplesPublished: bool

class SampleAnalysisConclusionBasic(BaseModel):
    Id: int
    Identification: str

class SampleClassBasic(BaseModel):
    Id: int
    Identification: str

class SampleMethodStatusHistoryBasic(BaseModel):
    Id: int
    MethodStatus: MethodStatusBasic
    IsRework: bool
    InProcess: bool
    EditionUser: 'UserBasic'
    EditionDateTime: Optional[datetime] = None
    ExecuteUser: 'UserBasic'
    ExecuteDateTime: date
    StartUser: 'UserBasic'
    StartDateTime: date

class SampleMethodBasic(BaseModel):
    Id: int
    AnalysisDeadline: date
    Conclusion: date
    Sample: 'SampleBasic'
    Method: MethodBasic
    ServiceArea: 'ServiceAreaBasic'
    CurrentStatus: SampleMethodStatusHistoryBasic

class SampleMethodQCTestBasic(BaseModel):
    Id: int
    QCTest: QCTestBasic
    SampleMethod: SampleMethodBasic

class TaskPrerequisiteAnalysisBasic(BaseModel):
    SampleMethodFinalized: bool
    MethodIdentification: str

class SampleMethodDetail(BaseModel):
    QCTests: List[SampleMethodQCTestBasic]
    PrerequisiteAnalyses: List[TaskPrerequisiteAnalysisBasic]
    AnalysisDeadlineEmpty: int
    ConclusionEmpty: int
    SampleCustomInfo: 'SampleCustomInfo'
    Id: int
    AnalysisDeadline: date
    Conclusion: date
    Sample: 'SampleBasic'
    Method: MethodBasic
    ServiceArea: 'ServiceAreaBasic'
    CurrentStatus: SampleMethodStatusHistoryBasic

class SamplePublishTypeBasic(BaseModel):
    Id: int
    Identification: str

class SampleStatusIdentification(BaseModel):
    Id: int
    Identification: str

class SampleTypeParentBasic(BaseModel):
    Id: int
    Identification: str
    Active: bool

class SampleTypeBasic(BaseModel):
    Prefix: str
    Active: bool
    SampleClassId: int
    SampleClass: SampleClassBasic
    SamplePublishTypeId: int
    SamplePublishType: SamplePublishTypeBasic
    SampleReasonId: int
    SampleReason: 'SampleReasonBasic'
    SampleTypeParentId: int
    SampleTypeParent: SampleTypeParentBasic
    ReferenceKey: Optional[str] = None
    PackagingAlert: bool
    Id: int
    Identification: str

class SendEmailRecipientIdentification(BaseModel):
    Id: int
    Identification: str

class SendEmailStatusIdentification(BaseModel):
    Id: int
    Identification: str

class SendEmailBasic(BaseModel):
    Id: int
    Identification: str
    EntityId: int
    Entity: EntityIdentification
    SampleStatusId: int
    SampleStatus: SampleStatusIdentification
    MethodStatusId: int
    MethodStatus: MethodStatusIdentification
    StatusId: int
    Status: SendEmailStatusIdentification
    Active: bool
    SendEmailRecipientId: int
    SendEmailRecipient: SendEmailRecipientIdentification

class UserIdentification(BaseModel):
    Id: int
    Identification: str