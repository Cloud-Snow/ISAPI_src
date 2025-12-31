using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Web;
using Cobalt;
using Cobalt.AllMetrics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Utilities;

internal abstract class CobaltRoundtripManager : RequestProcessorMultiplexier, IDisposable
{
	private class ReliabilityInfo
	{
		public uint StartTag { get; private set; }

		public uint SuccessTag { get; private set; }

		public uint ExpectedFailureTag { get; private set; }

		public uint UnexpectedFailureTag { get; private set; }

		public uint LatencyFailureTag { get; private set; }

		public string ScenarioName { get; private set; }

		public ReliabilityInfo(uint startTag, uint successTag, uint expectedFailureTag, uint unexpectedFailureTag, uint latencyFailureTag, string scenarioName)
		{
			StartTag = startTag;
			SuccessTag = successTag;
			ExpectedFailureTag = expectedFailureTag;
			UnexpectedFailureTag = unexpectedFailureTag;
			LatencyFailureTag = latencyFailureTag;
			ScenarioName = "Cobalt-" + scenarioName;
		}
	}

	private class ScenarioReliabilityInfo : ReliabilityInfo
	{
		public Type ScenarioType { get; private set; }

		public ScenarioReliabilityInfo(Type scenarioType, uint startTag, uint successTag, uint expectedFailureTag, uint unexpectedFailureTag, uint latencyFailureTag, string scenarioName)
			: base(startTag, successTag, expectedFailureTag, unexpectedFailureTag, latencyFailureTag, scenarioName)
		{
			ScenarioType = scenarioType;
		}
	}

	private class RequestReliabilityInfo : ReliabilityInfo
	{
		public Type RequestType { get; private set; }

		public RequestReliabilityInfo(Type requestType, uint startTag, uint successTag, uint expectedFailureTag, uint unexpectedFailureTag, uint latencyFailureTag, string scenarioName)
			: base(startTag, successTag, expectedFailureTag, unexpectedFailureTag, latencyFailureTag, scenarioName)
		{
			RequestType = requestType;
		}
	}

	private enum State
	{
		Initial,
		PreparedRoundtrip,
		Finished
	}

	private readonly ScenarioReliabilityInfo[] _scenarioReliabilityInfos = new ScenarioReliabilityInfo[15]
	{
		new ScenarioReliabilityInfo(typeof(ContentFfdScenario), TaggingUtilities.ReserveTag(8155973u), TaggingUtilities.ReserveTag(8155974u), TaggingUtilities.ReserveTag(8155975u), TaggingUtilities.ReserveTag(8155976u), TaggingUtilities.ReserveTag(8155977u), "ContentFullFileDownload"),
		new ScenarioReliabilityInfo(typeof(ContentPfdScenario), TaggingUtilities.ReserveTag(8155978u), TaggingUtilities.ReserveTag(8155979u), TaggingUtilities.ReserveTag(8155980u), TaggingUtilities.ReserveTag(8155981u), TaggingUtilities.ReserveTag(8155982u), "ContentPartialFileDownload"),
		new ScenarioReliabilityInfo(typeof(ContentFfuScenario), TaggingUtilities.ReserveTag(8155983u), TaggingUtilities.ReserveTag(8155984u), TaggingUtilities.ReserveTag(8155985u), TaggingUtilities.ReserveTag(8155986u), TaggingUtilities.ReserveTag(8155987u), "ContentFullFileUpload"),
		new ScenarioReliabilityInfo(typeof(ContentPfuScenario), TaggingUtilities.ReserveTag(8155988u), TaggingUtilities.ReserveTag(8155989u), TaggingUtilities.ReserveTag(8155990u), TaggingUtilities.ReserveTag(8155991u), TaggingUtilities.ReserveTag(8155992u), "ContentPartialFileUpload"),
		new ScenarioReliabilityInfo(typeof(FullSmallFileOpenScenario), TaggingUtilities.ReserveTag(8155993u), TaggingUtilities.ReserveTag(8155994u), TaggingUtilities.ReserveTag(8155995u), TaggingUtilities.ReserveTag(8155996u), TaggingUtilities.ReserveTag(8155997u), "FullSmallFileOpen"),
		new ScenarioReliabilityInfo(typeof(SmallFileOpenScenario), TaggingUtilities.ReserveTag(8196371u), TaggingUtilities.ReserveTag(8196372u), TaggingUtilities.ReserveTag(8196373u), TaggingUtilities.ReserveTag(8196374u), TaggingUtilities.ReserveTag(8196375u), "SmallFileOpen"),
		new ScenarioReliabilityInfo(typeof(FullSmallFileSaveScenario), TaggingUtilities.ReserveTag(8196376u), TaggingUtilities.ReserveTag(8196377u), TaggingUtilities.ReserveTag(8196378u), TaggingUtilities.ReserveTag(8196379u), TaggingUtilities.ReserveTag(8196380u), "FullSmallFileSave"),
		new ScenarioReliabilityInfo(typeof(SmallFileSaveScenario), TaggingUtilities.ReserveTag(8196381u), TaggingUtilities.ReserveTag(8196382u), TaggingUtilities.ReserveTag(8196383u), TaggingUtilities.ReserveTag(8196384u), TaggingUtilities.ReserveTag(8196385u), "SmallFileSave"),
		new ScenarioReliabilityInfo(typeof(OneNoteDownloadScenario), TaggingUtilities.ReserveTag(8196386u), TaggingUtilities.ReserveTag(8196387u), TaggingUtilities.ReserveTag(8196416u), TaggingUtilities.ReserveTag(8196417u), TaggingUtilities.ReserveTag(8196418u), "OneNoteDownload"),
		new ScenarioReliabilityInfo(typeof(OneNoteUploadScenario), TaggingUtilities.ReserveTag(8196419u), TaggingUtilities.ReserveTag(8196420u), TaggingUtilities.ReserveTag(8196421u), TaggingUtilities.ReserveTag(8196422u), TaggingUtilities.ReserveTag(8196423u), "OneNoteUpload"),
		new ScenarioReliabilityInfo(typeof(MsoSyncDownloadScenario), TaggingUtilities.ReserveTag(8196424u), TaggingUtilities.ReserveTag(8196425u), TaggingUtilities.ReserveTag(8196426u), TaggingUtilities.ReserveTag(8196427u), TaggingUtilities.ReserveTag(8196428u), "MsoSyncDownload"),
		new ScenarioReliabilityInfo(typeof(MsoSyncUploadScenario), TaggingUtilities.ReserveTag(8196429u), TaggingUtilities.ReserveTag(8196430u), TaggingUtilities.ReserveTag(8196431u), TaggingUtilities.ReserveTag(8196432u), TaggingUtilities.ReserveTag(8196433u), "MsoSyncUpload"),
		new ScenarioReliabilityInfo(typeof(FileCloseScenario), TaggingUtilities.ReserveTag(8196434u), TaggingUtilities.ReserveTag(8196435u), TaggingUtilities.ReserveTag(8196436u), TaggingUtilities.ReserveTag(8196437u), TaggingUtilities.ReserveTag(8196438u), "FileClose"),
		new ScenarioReliabilityInfo(typeof(BitsUploadScenario), TaggingUtilities.ReserveTag(8196439u), TaggingUtilities.ReserveTag(8196440u), TaggingUtilities.ReserveTag(8196441u), TaggingUtilities.ReserveTag(8196442u), TaggingUtilities.ReserveTag(8196443u), "BitsUpload"),
		new ScenarioReliabilityInfo(typeof(FileRenameScenario), TaggingUtilities.ReserveTag(8196444u), TaggingUtilities.ReserveTag(8196445u), TaggingUtilities.ReserveTag(8196446u), TaggingUtilities.ReserveTag(8196447u), TaggingUtilities.ReserveTag(8196448u), "FileRename")
	};

	private readonly RequestReliabilityInfo[] _requestReliabilityInfos = new RequestReliabilityInfo[52]
	{
		new RequestReliabilityInfo(typeof(AbortStreamUpdateRequest), TaggingUtilities.ReserveTag(8155998u), TaggingUtilities.ReserveTag(8155999u), TaggingUtilities.ReserveTag(8156000u), TaggingUtilities.ReserveTag(8156001u), TaggingUtilities.ReserveTag(8156002u), "AbortStreamUpdateRequest"),
		new RequestReliabilityInfo(typeof(AllocateExtendedGuidRangeRequest), TaggingUtilities.ReserveTag(8156003u), TaggingUtilities.ReserveTag(8156032u), TaggingUtilities.ReserveTag(8156033u), TaggingUtilities.ReserveTag(8156034u), TaggingUtilities.ReserveTag(8156035u), "AllocateExtendedGuidRangeRequest"),
		new RequestReliabilityInfo(typeof(AmIAloneRequest), TaggingUtilities.ReserveTag(8156036u), TaggingUtilities.ReserveTag(8156037u), TaggingUtilities.ReserveTag(8156038u), TaggingUtilities.ReserveTag(8156039u), TaggingUtilities.ReserveTag(8156040u), "AmIAloneRequest"),
		new RequestReliabilityInfo(typeof(CheckCoauthLockAvailabilityRequest), TaggingUtilities.ReserveTag(8156041u), TaggingUtilities.ReserveTag(8156042u), TaggingUtilities.ReserveTag(8156043u), TaggingUtilities.ReserveTag(8156044u), TaggingUtilities.ReserveTag(8156045u), "CheckCoauthLockAvailabilityRequest"),
		new RequestReliabilityInfo(typeof(CheckExclusiveLockAvailabilityRequest), TaggingUtilities.ReserveTag(8156046u), TaggingUtilities.ReserveTag(8156047u), TaggingUtilities.ReserveTag(8156048u), TaggingUtilities.ReserveTag(8156049u), TaggingUtilities.ReserveTag(8156050u), "CheckExclusiveLockAvailabilityRequest"),
		new RequestReliabilityInfo(typeof(CheckSchemaLockAvailabilityRequest), TaggingUtilities.ReserveTag(8156051u), TaggingUtilities.ReserveTag(8156052u), TaggingUtilities.ReserveTag(8156053u), TaggingUtilities.ReserveTag(8156054u), TaggingUtilities.ReserveTag(8156055u), "CheckSchemaLockAvailabilityRequest"),
		new RequestReliabilityInfo(typeof(CommitStreamUpdateRequest), TaggingUtilities.ReserveTag(8156056u), TaggingUtilities.ReserveTag(8156057u), TaggingUtilities.ReserveTag(8156058u), TaggingUtilities.ReserveTag(8156059u), TaggingUtilities.ReserveTag(8156060u), "CommitStreamUpdateRequest"),
		new RequestReliabilityInfo(typeof(ConfigurationRequest), TaggingUtilities.ReserveTag(8156061u), TaggingUtilities.ReserveTag(8156062u), TaggingUtilities.ReserveTag(8156063u), TaggingUtilities.ReserveTag(8156064u), TaggingUtilities.ReserveTag(8156065u), "ConfigurationRequest"),
		new RequestReliabilityInfo(typeof(ConvertCoauthLockToExclusiveLockRequest), TaggingUtilities.ReserveTag(8156066u), TaggingUtilities.ReserveTag(8156067u), TaggingUtilities.ReserveTag(8156096u), TaggingUtilities.ReserveTag(8156097u), TaggingUtilities.ReserveTag(8156098u), "ConvertCoauthLockToExclusiveLockRequest"),
		new RequestReliabilityInfo(typeof(ConvertExclusiveLockToSchemaLockRequest), TaggingUtilities.ReserveTag(8156099u), TaggingUtilities.ReserveTag(8156100u), TaggingUtilities.ReserveTag(8156101u), TaggingUtilities.ReserveTag(8156102u), TaggingUtilities.ReserveTag(8156103u), "ConvertExclusiveLockToSchemaLockRequest"),
		new RequestReliabilityInfo(typeof(ConvertExclusiveLockWithCoauthTransitionRequest), TaggingUtilities.ReserveTag(8156104u), TaggingUtilities.ReserveTag(8156105u), TaggingUtilities.ReserveTag(8156106u), TaggingUtilities.ReserveTag(8156107u), TaggingUtilities.ReserveTag(8156108u), "ConvertExclusiveLockWithCoauthTransitionRequest"),
		new RequestReliabilityInfo(typeof(ConvertSchemaLockToExclusiveLockRequest), TaggingUtilities.ReserveTag(8156109u), TaggingUtilities.ReserveTag(8156110u), TaggingUtilities.ReserveTag(8156111u), TaggingUtilities.ReserveTag(8156112u), TaggingUtilities.ReserveTag(8156113u), "ConvertSchemaLockToExclusiveLockRequest"),
		new RequestReliabilityInfo(typeof(CreateStreamUpdateSessionRequest), TaggingUtilities.ReserveTag(8156114u), TaggingUtilities.ReserveTag(8156115u), TaggingUtilities.ReserveTag(8156116u), TaggingUtilities.ReserveTag(8156117u), TaggingUtilities.ReserveTag(8156118u), "CreateStreamUpdateSessionRequest"),
		new RequestReliabilityInfo(typeof(DocMetaInfoRequest), TaggingUtilities.ReserveTag(8156119u), TaggingUtilities.ReserveTag(8156120u), TaggingUtilities.ReserveTag(8156121u), TaggingUtilities.ReserveTag(8156122u), TaggingUtilities.ReserveTag(8156123u), "DocMetaInfoRequest"),
		new RequestReliabilityInfo(typeof(ExitCoauthoringRequest), TaggingUtilities.ReserveTag(8156124u), TaggingUtilities.ReserveTag(8156125u), TaggingUtilities.ReserveTag(8156126u), TaggingUtilities.ReserveTag(8156127u), TaggingUtilities.ReserveTag(8156128u), "ExitCoauthoringRequest"),
		new RequestReliabilityInfo(typeof(GetCoauthoringStatusRequest), TaggingUtilities.ReserveTag(8156129u), TaggingUtilities.ReserveTag(8156130u), TaggingUtilities.ReserveTag(8156131u), TaggingUtilities.ReserveTag(8156160u), TaggingUtilities.ReserveTag(8156161u), "GetCoauthoringStatusRequest"),
		new RequestReliabilityInfo(typeof(GetExclusiveLockRequest), TaggingUtilities.ReserveTag(8156162u), TaggingUtilities.ReserveTag(8156163u), TaggingUtilities.ReserveTag(8156164u), TaggingUtilities.ReserveTag(8156165u), TaggingUtilities.ReserveTag(8156166u), "GetExclusiveLockRequest"),
		new RequestReliabilityInfo(typeof(GetSchemaLockRequest), TaggingUtilities.ReserveTag(8156167u), TaggingUtilities.ReserveTag(8156168u), TaggingUtilities.ReserveTag(8156169u), TaggingUtilities.ReserveTag(8156170u), TaggingUtilities.ReserveTag(8156171u), "GetSchemaLockRequest"),
		new RequestReliabilityInfo(typeof(GetStreamDataRequest), TaggingUtilities.ReserveTag(8156172u), TaggingUtilities.ReserveTag(8156173u), TaggingUtilities.ReserveTag(8156174u), TaggingUtilities.ReserveTag(8156175u), TaggingUtilities.ReserveTag(8156176u), "GetStreamDataRequest"),
		new RequestReliabilityInfo(typeof(GetVersionListRequest), TaggingUtilities.ReserveTag(8156177u), TaggingUtilities.ReserveTag(8156178u), TaggingUtilities.ReserveTag(8156179u), TaggingUtilities.ReserveTag(8156180u), TaggingUtilities.ReserveTag(8156181u), "GetVersionListRequest"),
		new RequestReliabilityInfo(typeof(JoinCoauthoringRequest), TaggingUtilities.ReserveTag(8156182u), TaggingUtilities.ReserveTag(8156183u), TaggingUtilities.ReserveTag(8156184u), TaggingUtilities.ReserveTag(8156185u), TaggingUtilities.ReserveTag(8156186u), "JoinCoauthoringRequest"),
		new RequestReliabilityInfo(typeof(JoinEditingSessionRequest), TaggingUtilities.ReserveTag(8156187u), TaggingUtilities.ReserveTag(8156188u), TaggingUtilities.ReserveTag(8156189u), TaggingUtilities.ReserveTag(8156190u), TaggingUtilities.ReserveTag(8156191u), "JoinEditingSessionRequest"),
		new RequestReliabilityInfo(typeof(LeaveEditingSessionRequest), TaggingUtilities.ReserveTag(8156192u), TaggingUtilities.ReserveTag(8156193u), TaggingUtilities.ReserveTag(8156194u), TaggingUtilities.ReserveTag(8156195u), TaggingUtilities.ReserveTag(8156224u), "LeaveEditingSessionRequest"),
		new RequestReliabilityInfo(typeof(LockStatusRequest), TaggingUtilities.ReserveTag(8156225u), TaggingUtilities.ReserveTag(8156226u), TaggingUtilities.ReserveTag(8156227u), TaggingUtilities.ReserveTag(8156228u), TaggingUtilities.ReserveTag(8156229u), "LockStatusRequest"),
		new RequestReliabilityInfo(typeof(MarkCoauthTransitionCompleteRequest), TaggingUtilities.ReserveTag(8156230u), TaggingUtilities.ReserveTag(8156231u), TaggingUtilities.ReserveTag(8156232u), TaggingUtilities.ReserveTag(8156233u), TaggingUtilities.ReserveTag(8156234u), "MarkCoauthTransitionCompleteRequest"),
		new RequestReliabilityInfo(typeof(NoOpRequest), TaggingUtilities.ReserveTag(8156235u), TaggingUtilities.ReserveTag(8156236u), TaggingUtilities.ReserveTag(8156237u), TaggingUtilities.ReserveTag(8156238u), TaggingUtilities.ReserveTag(8156239u), "NoOpRequest"),
		new RequestReliabilityInfo(typeof(PropertyEnumerateRequest), TaggingUtilities.ReserveTag(8156240u), TaggingUtilities.ReserveTag(8156241u), TaggingUtilities.ReserveTag(8156242u), TaggingUtilities.ReserveTag(8156243u), TaggingUtilities.ReserveTag(8156244u), "PropertyEnumerateRequest"),
		new RequestReliabilityInfo(typeof(PropertyGetRequest), TaggingUtilities.ReserveTag(8156245u), TaggingUtilities.ReserveTag(8156246u), TaggingUtilities.ReserveTag(8156247u), TaggingUtilities.ReserveTag(8156248u), TaggingUtilities.ReserveTag(8156249u), "PropertyGetRequest"),
		new RequestReliabilityInfo(typeof(PutChangesRequest), TaggingUtilities.ReserveTag(8156250u), TaggingUtilities.ReserveTag(8156251u), TaggingUtilities.ReserveTag(8156252u), TaggingUtilities.ReserveTag(8156253u), TaggingUtilities.ReserveTag(8156254u), "PutChangesRequest"),
		new RequestReliabilityInfo(typeof(PutDiagnosticStorageDumpRequest), TaggingUtilities.ReserveTag(8156255u), TaggingUtilities.ReserveTag(8156256u), TaggingUtilities.ReserveTag(8156257u), TaggingUtilities.ReserveTag(8156258u), TaggingUtilities.ReserveTag(8156259u), "PutDiagnosticStorageDumpRequest"),
		new RequestReliabilityInfo(typeof(QueryChangesRequest), TaggingUtilities.ReserveTag(8156288u), TaggingUtilities.ReserveTag(8156289u), TaggingUtilities.ReserveTag(8156290u), TaggingUtilities.ReserveTag(8156291u), TaggingUtilities.ReserveTag(8156292u), "QueryChangesRequest"),
		new RequestReliabilityInfo(typeof(QueryDiagnosticInfoRequest), TaggingUtilities.ReserveTag(8156293u), TaggingUtilities.ReserveTag(8156294u), TaggingUtilities.ReserveTag(8156295u), TaggingUtilities.ReserveTag(8156296u), TaggingUtilities.ReserveTag(8156297u), "QueryDiagnosticInfoRequest"),
		new RequestReliabilityInfo(typeof(QueryDiagnosticStorageDumpRequest), TaggingUtilities.ReserveTag(8156298u), TaggingUtilities.ReserveTag(8156299u), TaggingUtilities.ReserveTag(8156300u), TaggingUtilities.ReserveTag(8156301u), TaggingUtilities.ReserveTag(8156302u), "QueryDiagnosticStorageDumpRequest"),
		new RequestReliabilityInfo(typeof(QueryExpectedAccessRequest), TaggingUtilities.ReserveTag(8156303u), TaggingUtilities.ReserveTag(8156304u), TaggingUtilities.ReserveTag(8156305u), TaggingUtilities.ReserveTag(8156306u), TaggingUtilities.ReserveTag(8156307u), "QueryExpectedAccessRequest"),
		new RequestReliabilityInfo(typeof(QueryTotalDataElementSizeRequest), TaggingUtilities.ReserveTag(8156308u), TaggingUtilities.ReserveTag(8156309u), TaggingUtilities.ReserveTag(8156310u), TaggingUtilities.ReserveTag(8156311u), TaggingUtilities.ReserveTag(8156312u), "QueryTotalDataElementSizeRequest"),
		new RequestReliabilityInfo(typeof(RefreshCoauthoringSessionRequest), TaggingUtilities.ReserveTag(8156313u), TaggingUtilities.ReserveTag(8156314u), TaggingUtilities.ReserveTag(8156315u), TaggingUtilities.ReserveTag(8156316u), TaggingUtilities.ReserveTag(8156317u), "RefreshCoauthoringSessionRequest"),
		new RequestReliabilityInfo(typeof(RefreshEditingSessionRequest), TaggingUtilities.ReserveTag(8156318u), TaggingUtilities.ReserveTag(8156319u), TaggingUtilities.ReserveTag(8156320u), TaggingUtilities.ReserveTag(8156321u), TaggingUtilities.ReserveTag(8156322u), "RefreshEditingSessionRequest"),
		new RequestReliabilityInfo(typeof(RefreshExclusiveLockRequest), TaggingUtilities.ReserveTag(8156323u), TaggingUtilities.ReserveTag(8156352u), TaggingUtilities.ReserveTag(8156353u), TaggingUtilities.ReserveTag(8156354u), TaggingUtilities.ReserveTag(8156355u), "RefreshExclusiveLockRequest"),
		new RequestReliabilityInfo(typeof(RefreshSchemaLockRequest), TaggingUtilities.ReserveTag(8156356u), TaggingUtilities.ReserveTag(8156357u), TaggingUtilities.ReserveTag(8156358u), TaggingUtilities.ReserveTag(8156359u), TaggingUtilities.ReserveTag(8156360u), "RefreshSchemaLockRequest"),
		new RequestReliabilityInfo(typeof(ReleaseExclusiveLockRequest), TaggingUtilities.ReserveTag(8156361u), TaggingUtilities.ReserveTag(8156362u), TaggingUtilities.ReserveTag(8156363u), TaggingUtilities.ReserveTag(8156364u), TaggingUtilities.ReserveTag(8156365u), "ReleaseExclusiveLockRequest"),
		new RequestReliabilityInfo(typeof(ReleaseSchemaLockRequest), TaggingUtilities.ReserveTag(8156366u), TaggingUtilities.ReserveTag(8156367u), TaggingUtilities.ReserveTag(8156368u), TaggingUtilities.ReserveTag(8156369u), TaggingUtilities.ReserveTag(8156370u), "ReleaseSchemaLockRequest"),
		new RequestReliabilityInfo(typeof(RemoveEditorMetadataRequest), TaggingUtilities.ReserveTag(8156371u), TaggingUtilities.ReserveTag(8156372u), TaggingUtilities.ReserveTag(8156373u), TaggingUtilities.ReserveTag(8156374u), TaggingUtilities.ReserveTag(8156375u), "RemoveEditorMetadataRequest"),
		new RequestReliabilityInfo(typeof(RenameRequest), TaggingUtilities.ReserveTag(8156376u), TaggingUtilities.ReserveTag(8156377u), TaggingUtilities.ReserveTag(8156378u), TaggingUtilities.ReserveTag(8156379u), TaggingUtilities.ReserveTag(8156380u), "RenameRequest"),
		new RequestReliabilityInfo(typeof(RestoreVersionRequest), TaggingUtilities.ReserveTag(8156381u), TaggingUtilities.ReserveTag(8156382u), TaggingUtilities.ReserveTag(8156383u), TaggingUtilities.ReserveTag(8156384u), TaggingUtilities.ReserveTag(8156385u), "RestoreVersionRequest"),
		new RequestReliabilityInfo(typeof(ServerTimeRequest), TaggingUtilities.ReserveTag(8156386u), TaggingUtilities.ReserveTag(8156387u), TaggingUtilities.ReserveTag(8156416u), TaggingUtilities.ReserveTag(8156417u), TaggingUtilities.ReserveTag(8156418u), "ServerTimeRequest"),
		new RequestReliabilityInfo(typeof(SetStreamDataRequest), TaggingUtilities.ReserveTag(8156419u), TaggingUtilities.ReserveTag(8156420u), TaggingUtilities.ReserveTag(8156421u), TaggingUtilities.ReserveTag(8156422u), TaggingUtilities.ReserveTag(8156423u), "SetStreamDataRequest"),
		new RequestReliabilityInfo(typeof(StreamFragmentUpdateRequest), TaggingUtilities.ReserveTag(8156424u), TaggingUtilities.ReserveTag(8156425u), TaggingUtilities.ReserveTag(8156426u), TaggingUtilities.ReserveTag(8156427u), TaggingUtilities.ReserveTag(8156428u), "StreamFragmentUpdateRequest"),
		new RequestReliabilityInfo(typeof(UnknownCellRequest), TaggingUtilities.ReserveTag(8156429u), TaggingUtilities.ReserveTag(8156430u), TaggingUtilities.ReserveTag(8156431u), TaggingUtilities.ReserveTag(8156432u), TaggingUtilities.ReserveTag(8156433u), "UnknownCellRequest"),
		new RequestReliabilityInfo(typeof(UnsupportedRequest), TaggingUtilities.ReserveTag(8156434u), TaggingUtilities.ReserveTag(8156435u), TaggingUtilities.ReserveTag(8156436u), TaggingUtilities.ReserveTag(8156437u), TaggingUtilities.ReserveTag(8156438u), "UnsupportedRequest"),
		new RequestReliabilityInfo(typeof(UpdateEditorMetadataRequest), TaggingUtilities.ReserveTag(8156439u), TaggingUtilities.ReserveTag(8156440u), TaggingUtilities.ReserveTag(8156441u), TaggingUtilities.ReserveTag(8156442u), TaggingUtilities.ReserveTag(8156443u), "UpdateEditorMetadataRequest"),
		new RequestReliabilityInfo(typeof(VersionsRequest), TaggingUtilities.ReserveTag(8156444u), TaggingUtilities.ReserveTag(8156445u), TaggingUtilities.ReserveTag(8156446u), TaggingUtilities.ReserveTag(8156447u), TaggingUtilities.ReserveTag(8156448u), "VersionsRequest"),
		new RequestReliabilityInfo(typeof(WhoAmIRequest), TaggingUtilities.ReserveTag(8156449u), TaggingUtilities.ReserveTag(8156450u), TaggingUtilities.ReserveTag(8156451u), TaggingUtilities.ReserveTag(8156480u), TaggingUtilities.ReserveTag(8156481u), "WhoAmIRequest")
	};

	private bool _finalizedLogging;

	private RequestBatchLogInterceptor _requestBatchLogInterceptor;

	private State _state;

	private readonly StsCoauthRequestProcessor _coauthProcessor;

	private readonly StsEditorsTableRequestProcessor _editorsTableProcessor;

	private readonly StsCellRequestProcessor _cellRequestProcessor;

	private readonly StsCoauthExtensionsRequestProcessor _coauthExtensionsProcessor;

	private readonly DocMetaInfoAndVersionsRequestProcessor _docMetaInfoAndVersionsProcessor;

	private readonly StsVersioningRequestProcessor _versioningRequestProcessor;

	private readonly StsFileOperationRequestProcessor _fileOperationRequestProcessor;

	private readonly StsPropertiesRequestProcessor _propertiesRequestProcessor;

	private long _lengthBefore;

	public RequestBatch RequestBatch { get; private set; }

	public StsCellRequestProcessor StsCellRequestProcessor => _cellRequestProcessor;

	public SPFile File { get; private set; }

	public SPWeb Web { get; private set; }

	public string Url { get; private set; }

	public string WebUrl { get; private set; }

	public bool DisallowLogInterceptor { get; set; }

	public string LoggingTag { get; set; }

	private long CurrentLength
	{
		get
		{
			try
			{
				return File.Exists ? File.Length : 0;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8155939u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Monitorable, "Exception in CurrentLength: {0}", ex.ToString());
				return 0L;
			}
		}
	}

	private static bool IsSpoDeployment => false;

	protected CobaltRoundtripManager(DisposalEscrow disposalEscrow, RequestBatch requestBatch = null)
	{
		RequestBatch = requestBatch ?? new RequestBatch();
		_coauthProcessor = new StsCoauthRequestProcessor();
		AddProcessor(_coauthProcessor);
		_editorsTableProcessor = new StsEditorsTableRequestProcessor(disposalEscrow);
		AddProcessor(_editorsTableProcessor);
		_cellRequestProcessor = new StsCellRequestProcessor(disposalEscrow);
		AddProcessor(_cellRequestProcessor);
		_coauthExtensionsProcessor = new StsCoauthExtensionsRequestProcessor();
		AddProcessor(_coauthExtensionsProcessor);
		_docMetaInfoAndVersionsProcessor = new DocMetaInfoAndVersionsRequestProcessor();
		AddProcessor(_docMetaInfoAndVersionsProcessor);
		_versioningRequestProcessor = new StsVersioningRequestProcessor();
		AddProcessor(_versioningRequestProcessor);
		_fileOperationRequestProcessor = new StsFileOperationRequestProcessor();
		AddProcessor(_fileOperationRequestProcessor);
		_propertiesRequestProcessor = new StsPropertiesRequestProcessor();
		AddProcessor(_propertiesRequestProcessor);
		base.NoLogIntercept = true;
	}

	public void SetFile(SPFile spFile, SPWeb spWeb, string url, string webUrl)
	{
		File = spFile;
		Web = spWeb;
		Url = url;
		WebUrl = webUrl;
		_coauthProcessor.SpFile = spFile;
		_editorsTableProcessor.SpFile = spFile;
		_cellRequestProcessor.SpFile = spFile;
		_coauthExtensionsProcessor.SpFile = spFile;
		_docMetaInfoAndVersionsProcessor.SpFile = spFile;
		_docMetaInfoAndVersionsProcessor.SpWeb = spWeb;
		_versioningRequestProcessor.SpFile = spFile;
		_fileOperationRequestProcessor.SpFile = spFile;
		_propertiesRequestProcessor.SpFile = spFile;
		_lengthBefore = CurrentLength;
	}

	public void PrepareRoundtrip()
	{
		if (_state != State.Initial)
		{
			throw new InvalidOperationException();
		}
		try
		{
			OnPrepareRoundtrip();
			if (!DisallowLogInterceptor)
			{
				_requestBatchLogInterceptor = new RequestBatchLogInterceptor(RequestBatch);
			}
		}
		finally
		{
			_state = State.PreparedRoundtrip;
		}
	}

	public void Execute()
	{
		ExecuteRequestBatch(RequestBatch);
	}

	public void Finished(Error error)
	{
		if (_state != State.PreparedRoundtrip)
		{
			throw new InvalidOperationException();
		}
		if (File != null && File.Exists && RequestBatch.GenericRoundtripOption.Input.UseResourceId)
		{
			RequestBatch.GenericRoundtripOption.Output.ResourceId = File.UniqueId.ToString();
		}
		if (File != null)
		{
			RequestBatch.GenericRoundtripOption.Output.DocUrl = File.FullUrl;
		}
		RequestBatch.GenericRoundtripOption.Output.WebUrl = WebUrl;
		if (Web != null)
		{
			SPPerformanceInspector inspector = SPPerformanceInspector.GetInspector(Web.Site.WebApplication);
			if (inspector != null)
			{
				RequestBatch.GenericRoundtripOption.Output.HealthScore = inspector.HealthScore;
			}
		}
		if (error != null)
		{
			RequestBatch.FailAllIncompleteRequests(error);
		}
		if (_requestBatchLogInterceptor != null)
		{
			_requestBatchLogInterceptor.Dispose();
			_requestBatchLogInterceptor = null;
		}
		if (error == null)
		{
			OnFinishedNormally();
		}
		else
		{
			OnFinishedWithHighLevelException(error);
		}
		_state = State.Finished;
	}

	public void FinalizeLogging()
	{
		if (_finalizedLogging)
		{
			return;
		}
		_finalizedLogging = true;
		try
		{
			FinalizeLoggingInternal();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8185876u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Monitorable, $"FinalizeLogging exception. Exception: {ex}, Callstack: {ex.StackTrace}");
		}
	}

	private void FinalizeLoggingInternal()
	{
		LogWriter interceptLogWriters = GlobalLogWriter.Singleton.InterceptLogWriters;
		Guid guid = ((Web != null && Web.Site != null) ? Web.Site.ID : Guid.Empty);
		string siteId = ((guid != Guid.Empty) ? guid.ToString() : null);
		Guid docId = Guid.Empty;
		byte level = 0;
		if (File != null && File.Exists)
		{
			guid = File.Web.Site.ID;
			docId = File.UniqueId;
			level = (byte)File.Level;
		}
		RoundtripDetails roundtripDetails = new RoundtripDetails(RequestBatch, (ulong)_lengthBefore, (ulong)CurrentLength, Path.GetExtension(File.Name));
		string requestResult = ConciseLogging(interceptLogWriters, siteId, docId, level);
		LogReliabilityEventsForScenarios(roundtripDetails);
		LogReliabilityEventsForRequests();
		string conciseStatement = ServerLogging.GetConciseStatement(RequestBatch, ULS.ShouldTrace(ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.VerboseEx) ? ServerLogging.ConciseStatementOptions.All : ServerLogging.ConciseStatementOptions.Default);
		ULS.SendTraceTag(8155971u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, conciseStatement);
		interceptLogWriters?.WriteMessage(new LogParams(Log.Tag.Host, Log.Level.Info), conciseStatement);
		Error[] array = (from r in RequestBatch.Requests
			where r.Failed
			select r.Error).ToArray();
		if (array.Length > 0)
		{
			ULS.SendTraceTag(8155972u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, string.Format("RequestBatch Failed: {0}", string.Join(", ", array.OrderBy((Error e) => e.RawErrorValue))));
		}
		byte[] array2 = null;
		if (IsSpoDeployment)
		{
			RequestBatchTelemetry requestBatchTelemetry = new RequestBatchTelemetry(RequestBatch);
			array2 = requestBatchTelemetry.SerializeToArray();
			if (array2.Length > 2048)
			{
				ULS.SendTraceTag(8208993u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, $"RequestBatchTelemetry serialization exceeds max size of 2048: {array2.Length}");
				array2 = new byte[2] { 255, 238 };
			}
		}
		HttpContext current = HttpContext.Current;
		if (current != null)
		{
			CobaltRequestUsageData cobaltRequestUsageData = CollectCobaltRequestUsageData(this, File, requestResult, roundtripDetails, array2);
			if (cobaltRequestUsageData != null)
			{
				current.Items["CobaltRequestUsageData"] = cobaltRequestUsageData;
			}
		}
		if (IsSpoDeployment)
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary["CobaltTelemetry"] = Convert.ToBase64String(array2);
			SPUserEngagement.WriteLog("FileIO-CobaltTelemetry", dictionary);
		}
	}

	public void Dispose()
	{
		FinalizeLogging();
	}

	private string ConciseLogging(LogWriter interceptLogWriter, string siteId, Guid docId, byte level)
	{
		string result = null;
		if (StsCellRequestProcessor != null)
		{
			foreach (Request request in RequestBatch.GetRequests(RequestCategory.Cell, RequestCategory.Stream))
			{
				if (string.IsNullOrEmpty(request.GenericRoundtripOption.Input.DocUrl) && File != null && File.Web != null)
				{
					request.GenericRoundtripOption.Input.DocUrl = string.Format(CultureInfo.InvariantCulture, "{0}/{1}", new object[2]
					{
						File.Web.Url,
						File.Url
					});
				}
				if (SPMonitoredScope.Current != null)
				{
					HostBlobDataCounter monitor = SPMonitoredScope.Current.GetMonitor<HostBlobDataCounter>();
					HostBlobStoreMetrics metrics = request.GetMetrics<HostBlobStoreMetrics>();
					if (monitor != null && metrics != null)
					{
						monitor.AddMetrics(metrics);
					}
				}
				string text = ((File != null && File.Web != null && File.Web.CurrentUser != null) ? File.Web.CurrentUser.LoginName : "Unknown User");
				if (LoggingTag == null)
				{
					LoggingTag = string.Empty;
				}
				LoggingTag += string.Format(CultureInfo.InvariantCulture, "[SiteId: {0}][DocId: {1}][Level: {2}]", new object[3] { siteId, docId, level });
				ConciseLogEntry entry = ConciseLogEntry.Create(request, text, LoggingTag);
				string message = UlsLogFormatter.GetMessage(entry);
				ULS.SendTraceTag(8155968u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Medium, message);
				interceptLogWriter?.WriteMessage(new LogParams(Log.Tag.Host, Log.Level.Info), message);
				SPReliabilityMonitorBase.WriteStartTag(8155969u, "CobaltCellStorageOperation", text, Guid.Empty, SPLogType.Diagnostic, SlapiLogFormatter.GetFields(entry));
				if (request.Failed)
				{
					ULS.SendTraceTag(8155970u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, $"Request Failed: {request.Error}");
				}
				if (request.PartitionId == FilePartitionId.Content && (request is QueryChangesRequest || request is PutChangesRequest))
				{
					result = (request.CompletedSuccessfully ? "Success" : request.Error.ToString());
				}
			}
		}
		return result;
	}

	private void LogReliabilityEventsForScenarios(RoundtripDetails roundtripDetails)
	{
		IEnumerable<Scenario> enumerable = Scenario.Get(roundtripDetails);
		foreach (Scenario scenario in enumerable)
		{
			ScenarioReliabilityInfo[] scenarioReliabilityInfos = _scenarioReliabilityInfos;
			Func<ScenarioReliabilityInfo, bool> predicate = (ScenarioReliabilityInfo x) => x.ScenarioType == scenario.GetType();
			ScenarioReliabilityInfo scenarioReliabilityInfo = scenarioReliabilityInfos.FirstOrDefault(predicate);
			if (scenarioReliabilityInfo == null)
			{
				continue;
			}
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioReliabilityInfo.ScenarioName, scenarioReliabilityInfo.StartTag, scenarioReliabilityInfo.SuccessTag, scenarioReliabilityInfo.UnexpectedFailureTag);
			switch (scenario.Result)
			{
			case ScenarioResult.Success:
				sPReliabilityMonitor.Success();
				break;
			case ScenarioResult.ExpectedFailure:
				sPReliabilityMonitor.ExpectedFailure(scenarioReliabilityInfo.ExpectedFailureTag, scenario.FailureMessage);
				break;
			case ScenarioResult.UnexpectedFailure:
				sPReliabilityMonitor.UnexpectedFailure(scenario.FailureMessage);
				break;
			}
			if (scenario.LatencyFailure)
			{
				sPReliabilityMonitor.UnexpectedFailure(scenarioReliabilityInfo.LatencyFailureTag, "Latency failure");
			}
		}
	}

	private void LogReliabilityEventsForRequests()
	{
		foreach (Request request in RequestBatch.Requests)
		{
			RequestReliabilityInfo[] requestReliabilityInfos = _requestReliabilityInfos;
			Func<RequestReliabilityInfo, bool> predicate = (RequestReliabilityInfo x) => x.RequestType == request.GetType();
			RequestReliabilityInfo requestReliabilityInfo = requestReliabilityInfos.FirstOrDefault(predicate);
			if (requestReliabilityInfo == null)
			{
				continue;
			}
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(requestReliabilityInfo.ScenarioName, requestReliabilityInfo.StartTag, requestReliabilityInfo.SuccessTag, requestReliabilityInfo.UnexpectedFailureTag);
			if (request.Error == null)
			{
				sPReliabilityMonitor.Success();
				continue;
			}
			ErrorInfo errorInfo = request.Error.ErrorValue.GetErrorInfo();
			if (errorInfo.HasFlag(ErrorInfo.ExpectedFailure))
			{
				sPReliabilityMonitor.ExpectedFailure(requestReliabilityInfo.ExpectedFailureTag, request.Error.ToString());
			}
			else
			{
				sPReliabilityMonitor.UnexpectedFailure(request.Error.ToString());
			}
		}
	}

	private static CobaltRequestUsageData CollectCobaltRequestUsageData(CobaltRoundtripManager roundtripManager, SPFile spFile, string requestResult, RoundtripDetails roundtripDetails, byte[] serializedRequestBatchTelemetry)
	{
		CobaltRequestUsageData cobaltRequestUsageData = null;
		try
		{
			cobaltRequestUsageData = new CobaltRequestUsageData();
			if (spFile != null)
			{
				cobaltRequestUsageData.DocumentPath = "/" + spFile.Url;
			}
			cobaltRequestUsageData.EventName = EventLogInfo.GetEventName(roundtripDetails);
			ResourceConsumptionMetrics metrics = roundtripManager.RequestBatch.GetMetrics<ResourceConsumptionMetrics>();
			if (metrics != null)
			{
				cobaltRequestUsageData.RoundtripMilliseconds = (long)metrics.WallClockTimeInMsec;
			}
			if (Guid.TryParse(roundtripManager.RequestBatch.GenericRoundtripOption.Input.CorrelationId, out var result))
			{
				cobaltRequestUsageData.ClientCorrelationId = result;
			}
			foreach (Request request in roundtripManager.RequestBatch.Requests)
			{
				if (request is PutChangesRequest)
				{
					CellRequestConciseLoggingMetrics metrics2 = request.GetMetrics<CellRequestConciseLoggingMetrics>();
					if (metrics2 != null)
					{
						cobaltRequestUsageData.OriginalFileSize = metrics2.OldFileSize;
						cobaltRequestUsageData.FinalFileSize = metrics2.NewFileSize;
					}
				}
			}
			if (IsSpoDeployment)
			{
				cobaltRequestUsageData.CobaltTelemetry = serializedRequestBatchTelemetry;
				cobaltRequestUsageData.ContentRequestResult = requestResult;
				cobaltRequestUsageData.ClientScenarioFlags = roundtripDetails.RequestBatch.CoreRoundtripOption.Input.RoundtripClientScenario.GetUInt32Value();
			}
		}
		catch (Exception ex)
		{
			cobaltRequestUsageData = null;
			ULS.SendExceptionTag(8156482u, ULSCat.msoulscat_WSS_Cobalt, ex, "An exception was thrown while collecting Cobalt information for RequestUsage logging; this should not happen and must be fixed.");
		}
		return cobaltRequestUsageData;
	}

	protected abstract void OnPrepareRoundtrip();

	protected abstract void OnFinishedNormally();

	protected abstract void OnFinishedWithHighLevelException(Error error);
}
