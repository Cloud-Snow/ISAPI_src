using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.AccessControl;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.Win32;

namespace Microsoft.Office.Server.Administration;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Guid("71116D72-7753-4023-8D9F-3E497B1032BF")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DiagnosticsService : SPDiagnosticsServiceBase, IDiagnosticsManager
{
	private class DiagnosticsLevel : SPAutoSerializingObject
	{
	}

	[Guid("391B3E9F-A970-49e1-B605-3970A748D9A5")]
	private class DiagnosticsServiceTimerJobDefinition : SPJobDefinition
	{
		public override string Description => SPResource.GetString("DiagnosticsServiceJobDescription");

		public override string DisplayName => SPResource.GetString("DiagnosticsServiceJobTitle");

		public DiagnosticsServiceTimerJobDefinition()
		{
		}

		public DiagnosticsServiceTimerJobDefinition(string name, SPService service)
			: base(name, service, null, SPJobLockType.None)
		{
		}

		public override void Execute(Guid targetInstanceId)
		{
			ULS.SendTraceTag(1664186166u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Executing {0} timer job", GetType());
			DiagnosticsService local = Local;
			PushToRegistry(local, skipLogLocation: false);
		}
	}

	private const string s_RegDaysToKeepLogs = "DaysToKeepLogs";

	private const string s_RegLogMaxDiskSpaceUsageEnabled = "LogMaxDiskSpaceUsageEnabled";

	private const string s_RegLogDiskSpaceUsageGB = "LogDiskSpaceUsageGB";

	private const string s_RegLogCutInterval = "LogCutInterval";

	private const string s_RegFloodProtectionEnabled = "FloodProtectionEnabled";

	private const string s_RegFloodProtectionThreshold = "FloodProtectionThreshold";

	private const string s_RegFloodProtectionTriggerPeriod = "FloodProtectionTriggerPeriod";

	private const string s_RegFloodProtectionQuietPeriod = "FloodProtectionQuietPeriod";

	private const string s_RegFloodProtectionNotifyInterval = "FloodProtectionNotifyInterval";

	private const string s_RegWatsonEnabled = "WatsonEnabled";

	private const string s_RegWatsonRCDownloadEnabled = "DownloadErrorReportingUpdates";

	private const string s_RegEventThresholds = "EventThreshold";

	private const string s_RegTraceThresholds = "TraceThreshold";

	private const string s_RegAllowLegacyTraceProviders = "AllowLegacyTraceProviders";

	private const string s_RegSqmEnabled = "QMEnable";

	private const string s_RegSqmUID = "UID";

	private const string s_DiagnosticsSubkey = "Diagnostics";

	private const string s_WerReportingQueuePath = "Microsoft\\Windows\\Wer\\ReportQueue";

	private const string s_WerReportingArchivePath = "Microsoft\\Windows\\Wer\\ReportArchive";

	private const string s_WorkerProcessGroup = "WSS_WPG";

	private const string s_WSSAdminGroup = "WSS_ADMIN_WPG";

	private const string s_WSSRestrictedGroup = "WSS_RESTRICTED_WPG_V4";

	private const string s_RegWinEvtKey = "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\WINEVT\\Publishers\\{0:B}";

	private const string s_RegWinEvtValue = "MessageFileName";

	private const string s_RegKeyRoot = "SOFTWARE\\Microsoft\\Office Server\\16.0";

	private const string s_RegLogfileLocation = "LogPath";

	private static int MAX_THROTTLLING_CONFIG_SIZE = 8192;

	private static object s_lock = new object();

	private static readonly Guid s_EventPublisher = new Guid("c33b4f2a-64e9-4b39-bd72-f0c2f27a619a");

	public static string UlsCapSid => "S-1-15-3-3360988622-3069885210";

	protected override string ResourceDll => GetResourceDllFromProviderGuid(s_EventPublisher);

	public override bool Hidden => true;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static DiagnosticsService Local => SPDiagnosticsServiceBase.GetLocal<DiagnosticsService>();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override string TypeName => StringResourceManager.GetString("DiagnosticsServiceTypeName");

	public override string Description => StringResourceManager.GetString("DiagnosticsServiceDescription");

	protected override IEnumerable<SPDiagnosticsArea> ProvideAreas()
	{
		yield return new SPDiagnosticsArea("Access Services", 1125187584u, 1125187584u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 1125220359u, 87101447u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Application Design", null, TraceSeverity.Medium, EventSeverity.Information, 1125220363u, 87101451u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Application Publishing", null, TraceSeverity.Medium, EventSeverity.Information, 1125220355u, 87101443u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Layer", null, TraceSeverity.Medium, EventSeverity.Information, 1125220354u, 87101442u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Pipeline", null, TraceSeverity.Medium, EventSeverity.Information, 1125220367u, 87101455u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Database Connection Management", null, TraceSeverity.Medium, EventSeverity.Information, 1125220364u, 87101452u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Expression Service", null, TraceSeverity.Medium, EventSeverity.Information, 1125220362u, 87101450u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("External Data", null, TraceSeverity.Medium, EventSeverity.Information, 1125220366u, 87101454u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Host Layer", null, TraceSeverity.Medium, EventSeverity.Information, 1125220365u, 87101453u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Macro Processor", null, TraceSeverity.Medium, EventSeverity.Information, 1125220356u, 87101444u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Query Processor", null, TraceSeverity.Medium, EventSeverity.Information, 1125220357u, 87101445u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Test Layer", null, TraceSeverity.Medium, EventSeverity.Information, 1125220353u, 87101441u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unknown", null, TraceSeverity.Medium, EventSeverity.Information, 1125220360u, 87101448u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("User Interface", null, TraceSeverity.Medium, EventSeverity.Information, 1125220358u, 87101446u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Web Front End", null, TraceSeverity.Medium, EventSeverity.Information, 1125220361u, 87101449u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Access Services 2010", 1286602752u, 1286602752u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 1286635527u, 80412679u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Application Design", null, TraceSeverity.Medium, EventSeverity.Information, 1286635531u, 80412683u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Application Publishing", null, TraceSeverity.Medium, EventSeverity.Information, 1286635523u, 80412675u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Layer", null, TraceSeverity.Medium, EventSeverity.Information, 1286635522u, 80412674u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Database Connection Management", null, TraceSeverity.Medium, EventSeverity.Information, 1286635532u, 80412684u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Expression Service", null, TraceSeverity.Medium, EventSeverity.Information, 1286635530u, 80412682u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Macro Processor", null, TraceSeverity.Medium, EventSeverity.Information, 1286635524u, 80412676u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Query Processor", null, TraceSeverity.Medium, EventSeverity.Information, 1286635525u, 80412677u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unknown", null, TraceSeverity.Medium, EventSeverity.Information, 1286635528u, 80412680u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("User Interface", null, TraceSeverity.Medium, EventSeverity.Information, 1286635526u, 80412678u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Web Front End", null, TraceSeverity.Medium, EventSeverity.Information, 1286635529u, 80412681u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Document Conversions", 1873870848u, 1873870848u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Launcher Service", null, TraceSeverity.Medium, EventSeverity.Information, 1873903618u, 117116930u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Load Balancer Service", null, TraceSeverity.Medium, EventSeverity.Information, 1873903619u, 117116931u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SharePoint Foundation", null, TraceSeverity.Medium, EventSeverity.Information, 1873903620u, 117116932u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Document Management Server", 3884777472u, 3884777472u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Content Organizer", null, TraceSeverity.Medium, EventSeverity.Information, 3884810247u, 259575815u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Discovery", null, TraceSeverity.Medium, EventSeverity.Information, 3884810250u, 259575818u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Document Conversions", null, TraceSeverity.Medium, EventSeverity.Information, 3884810248u, 259575816u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Document Management", null, TraceSeverity.Medium, EventSeverity.Information, 3884810241u, 259575809u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Document Sets", null, TraceSeverity.Medium, EventSeverity.Information, 3884810246u, 259575814u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Holds", null, TraceSeverity.Medium, EventSeverity.Information, 3884810249u, 259575817u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Information Policy Management", null, TraceSeverity.Medium, EventSeverity.Information, 3884810243u, 259575811u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Information Rights Management", null, TraceSeverity.Medium, EventSeverity.Information, 3884810251u, 259575819u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("IPAED Error Optics", null, TraceSeverity.Medium, EventSeverity.Information, 3884810254u, 259575822u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("IPAED Perf Optics", null, TraceSeverity.Medium, EventSeverity.Information, 3884810253u, 259575821u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("IPAED Usage Optics", null, TraceSeverity.Medium, EventSeverity.Information, 3884810252u, 259575820u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Records Center", null, TraceSeverity.Medium, EventSeverity.Information, 3884810242u, 259575810u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Reporting", null, TraceSeverity.Medium, EventSeverity.Information, 3884810245u, 259575813u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unified Dlp Policy Application", null, TraceSeverity.Medium, EventSeverity.Information, 3884810256u, 259575824u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unified Policy", null, TraceSeverity.Medium, EventSeverity.Information, 3884810255u, 259575823u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Workflow Features", null, TraceSeverity.Medium, EventSeverity.Information, 3884810244u, 259575812u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("eApproval", 3773169664u, 3773169664u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Enhanced Group Management Pages", null, TraceSeverity.Medium, EventSeverity.Information, 3773202434u, 235823106u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Library", null, TraceSeverity.Medium, EventSeverity.Information, 3773202435u, 235823107u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Schedules", null, TraceSeverity.Medium, EventSeverity.Information, 3773202437u, 235823109u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SOAP", null, TraceSeverity.Medium, EventSeverity.Information, 3773202438u, 235823110u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Education", 2840133632u, 2840133632u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Academic Library", null, TraceSeverity.Medium, EventSeverity.Information, 2840166409u, 194285577u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 2840166411u, 194285579u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Change Puller", null, TraceSeverity.Medium, EventSeverity.Information, 2840166413u, 194285581u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Access Layer", null, TraceSeverity.Medium, EventSeverity.Information, 2840166401u, 194285569u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Aggregation", null, TraceSeverity.Medium, EventSeverity.Information, 2840166402u, 194285570u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Exchange Integration", null, TraceSeverity.Medium, EventSeverity.Information, 2840166405u, 194285573u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Lync Integration", null, TraceSeverity.Medium, EventSeverity.Information, 2840166404u, 194285572u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Notifications", null, TraceSeverity.Medium, EventSeverity.Information, 2840166406u, 194285574u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Presentation Layer", null, TraceSeverity.Medium, EventSeverity.Information, 2840166412u, 194285580u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Provisioning", null, TraceSeverity.Medium, EventSeverity.Information, 2840166407u, 194285575u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Quiz", null, TraceSeverity.Medium, EventSeverity.Information, 2840166410u, 194285578u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unified Data Warehouse", null, TraceSeverity.Medium, EventSeverity.Information, 2840166408u, 194285576u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Excel Services Application", 663617536u, 663617536u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 663650311u, 41476103u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Browser", null, TraceSeverity.Medium, EventSeverity.Information, 663650310u, 41476102u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Cache", null, TraceSeverity.Medium, EventSeverity.Information, 663650308u, 41476100u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Chart Layout", null, TraceSeverity.Medium, EventSeverity.Information, 663650316u, 41476108u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Model", null, TraceSeverity.Medium, EventSeverity.Information, 663650314u, 41476106u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS", null, TraceSeverity.Medium, EventSeverity.Information, 663650317u, 41476109u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS BIExplore", null, TraceSeverity.Medium, EventSeverity.Information, 663650324u, 41476116u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Chart", null, TraceSeverity.Medium, EventSeverity.Information, 663650323u, 41476115u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Comments", null, TraceSeverity.Medium, EventSeverity.Information, 663650328u, 41476120u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS ExcelEverywhere", null, TraceSeverity.Medium, EventSeverity.Information, 663650326u, 41476118u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS FloatingObjects", null, TraceSeverity.Medium, EventSeverity.Information, 663650322u, 41476114u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Grid", null, TraceSeverity.Medium, EventSeverity.Information, 663650318u, 41476110u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS HeaderResize", null, TraceSeverity.Medium, EventSeverity.Information, 663650319u, 41476111u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Keyboard", null, TraceSeverity.Medium, EventSeverity.Information, 663650320u, 41476112u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Nov", null, TraceSeverity.Medium, EventSeverity.Information, 663650325u, 41476117u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Test", null, TraceSeverity.Medium, EventSeverity.Information, 663650321u, 41476113u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("EWAJS Tp", null, TraceSeverity.Medium, EventSeverity.Information, 663650327u, 41476119u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Excel Calculation Services", null, TraceSeverity.Medium, EventSeverity.Information, 663650306u, 41476098u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Excel Mobile Viewer", null, TraceSeverity.Medium, EventSeverity.Information, 663650313u, 41476105u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Excel Web Services", null, TraceSeverity.Medium, EventSeverity.Information, 663650305u, 41476097u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("External Data", null, TraceSeverity.Medium, EventSeverity.Information, 663650307u, 41476099u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Revision Infrastructure", null, TraceSeverity.Medium, EventSeverity.Information, 663650315u, 41476107u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Session", null, TraceSeverity.Medium, EventSeverity.Information, 663650309u, 41476101u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Web Front End", null, TraceSeverity.Medium, EventSeverity.Information, 663650312u, 41476104u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("InfoPath Forms Services", 2739470336u, 2739470336u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 2739503105u, 171216897u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Conversion and Deployment", null, TraceSeverity.Medium, EventSeverity.Information, 2739503106u, 171216898u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Maintenance", null, TraceSeverity.Medium, EventSeverity.Information, 2739503119u, 171216911u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Runtime", null, TraceSeverity.Medium, EventSeverity.Information, 2739503107u, 171216899u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Runtime - Business Logic", null, TraceSeverity.Medium, EventSeverity.Information, 2739503108u, 171216900u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Runtime - Data Connections", null, TraceSeverity.Medium, EventSeverity.Information, 2739503109u, 171216901u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Runtime - State Service", null, TraceSeverity.Medium, EventSeverity.Information, 2739503110u, 171216902u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Office Automation Services", 58523648u, 58523648u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Broadcast", null, TraceSeverity.Medium, EventSeverity.Information, 58556464u, 20434992u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Broadcast Backend", null, TraceSeverity.Medium, EventSeverity.Information, 58556466u, 20434994u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Broadcast Health Monitoring", null, TraceSeverity.Medium, EventSeverity.Information, 58556469u, 20434997u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Broadcast Services", null, TraceSeverity.Medium, EventSeverity.Information, 58556468u, 20434996u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Broadcast UI", null, TraceSeverity.Medium, EventSeverity.Information, 58556467u, 20434995u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Broadcast Web Services", null, TraceSeverity.Medium, EventSeverity.Information, 58556465u, 20434993u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Browser SQM", null, TraceSeverity.Medium, EventSeverity.Information, 58556453u, 20434981u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Cell Storage Library", null, TraceSeverity.Medium, EventSeverity.Information, 58556456u, 20434984u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Cell Storage Log File Output", null, TraceSeverity.Medium, EventSeverity.Information, 58556458u, 20434986u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Cell Storage Technical Details", null, TraceSeverity.Medium, EventSeverity.Information, 58556457u, 20434985u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("End-to-end Office Performance", null, TraceSeverity.Medium, EventSeverity.Information, 58556461u, 20434989u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Load Balancer", null, TraceSeverity.Medium, EventSeverity.Information, 58556423u, 20434951u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Mobile Redirection", null, TraceSeverity.Medium, EventSeverity.Information, 58556480u, 20435008u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Mobile WAC infrastructure", null, TraceSeverity.Medium, EventSeverity.Information, 58556460u, 20434988u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Foundation Classes", null, TraceSeverity.Medium, EventSeverity.Information, 58556470u, 20434998u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Online Cell Storage", null, TraceSeverity.Medium, EventSeverity.Information, 58556451u, 20434979u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Online common", null, TraceSeverity.Medium, EventSeverity.Information, 58556420u, 20434948u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Online Editors Table", null, TraceSeverity.Medium, EventSeverity.Information, 58556473u, 20435001u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Online Exceptions", null, TraceSeverity.Medium, EventSeverity.Information, 58556429u, 20434957u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Online Shared", null, TraceSeverity.Medium, EventSeverity.Information, 58556428u, 20434956u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Viewing Architecture", null, TraceSeverity.Medium, EventSeverity.Information, 58556419u, 20434947u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("OneNote Online Merge Module", null, TraceSeverity.Medium, EventSeverity.Information, 58556424u, 20434952u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("OneNote Online Search", null, TraceSeverity.Medium, EventSeverity.Information, 58556425u, 20434953u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("OneNote Online Storage", null, TraceSeverity.Medium, EventSeverity.Information, 58556426u, 20434954u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Page Statistics", null, TraceSeverity.Medium, EventSeverity.Information, 58556471u, 20434999u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint", null, TraceSeverity.Medium, EventSeverity.Information, 58556436u, 20434964u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint administration", null, TraceSeverity.Medium, EventSeverity.Information, 58556447u, 20434975u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint document", null, TraceSeverity.Medium, EventSeverity.Information, 58556440u, 20434968u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint editing", null, TraceSeverity.Medium, EventSeverity.Information, 58556444u, 20434972u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint file manager", null, TraceSeverity.Medium, EventSeverity.Information, 58556443u, 20434971u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint Front End", null, TraceSeverity.Medium, EventSeverity.Information, 58556437u, 20434965u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint initialization", null, TraceSeverity.Medium, EventSeverity.Information, 58556439u, 20434967u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint Mobile Viewer", null, TraceSeverity.Medium, EventSeverity.Information, 58556448u, 20434976u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint render", null, TraceSeverity.Medium, EventSeverity.Information, 58556442u, 20434970u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint slide load", null, TraceSeverity.Medium, EventSeverity.Information, 58556441u, 20434969u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint static", null, TraceSeverity.Medium, EventSeverity.Information, 58556446u, 20434974u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint viewer", null, TraceSeverity.Medium, EventSeverity.Information, 58556445u, 20434973u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerPoint Web Services", null, TraceSeverity.Medium, EventSeverity.Information, 58556438u, 20434966u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Proofing", null, TraceSeverity.Medium, EventSeverity.Information, 58556435u, 20434963u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Sample Service", null, TraceSeverity.Medium, EventSeverity.Information, 58556421u, 20434949u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Sample Watchdog", null, TraceSeverity.Medium, EventSeverity.Information, 58556422u, 20434950u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Sandbox Host", null, TraceSeverity.Medium, EventSeverity.Information, 58556452u, 20434980u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Security Context", null, TraceSeverity.Medium, EventSeverity.Information, 58556472u, 20435000u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Service Test Host Web", null, TraceSeverity.Medium, EventSeverity.Information, 58556454u, 20434982u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Service Test Host Wshi", null, TraceSeverity.Medium, EventSeverity.Information, 58556455u, 20434983u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SQM QoS Service", null, TraceSeverity.Medium, EventSeverity.Information, 58556462u, 20434990u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SQM QoS Service Watchdog", null, TraceSeverity.Medium, EventSeverity.Information, 58556463u, 20434991u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio AppControls", null, TraceSeverity.Medium, EventSeverity.Information, 58556492u, 20435020u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Application", null, TraceSeverity.Medium, EventSeverity.Information, 58556481u, 20435009u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Application Boot Sequence", null, TraceSeverity.Medium, EventSeverity.Information, 58556482u, 20435010u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Command", null, TraceSeverity.Medium, EventSeverity.Information, 58556494u, 20435022u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Controller", null, TraceSeverity.Medium, EventSeverity.Information, 58556495u, 20435023u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Data Model", null, TraceSeverity.Medium, EventSeverity.Information, 58556489u, 20435017u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Document", null, TraceSeverity.Medium, EventSeverity.Information, 58556485u, 20435013u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio File Store", null, TraceSeverity.Medium, EventSeverity.Information, 58556487u, 20435015u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Front End Web Service", null, TraceSeverity.Medium, EventSeverity.Information, 58556483u, 20435011u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Loader", null, TraceSeverity.Medium, EventSeverity.Information, 58556488u, 20435016u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Recalc", null, TraceSeverity.Medium, EventSeverity.Information, 58556493u, 20435021u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Renderer", null, TraceSeverity.Medium, EventSeverity.Information, 58556490u, 20435018u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server", null, TraceSeverity.Medium, EventSeverity.Information, 58556511u, 20435039u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Commands", null, TraceSeverity.Medium, EventSeverity.Information, 58556497u, 20435025u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Content Model", null, TraceSeverity.Medium, EventSeverity.Information, 58556496u, 20435024u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Core", null, TraceSeverity.Medium, EventSeverity.Information, 58556512u, 20435040u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Data Connectivity", null, TraceSeverity.Medium, EventSeverity.Information, 58556498u, 20435026u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Data Model", null, TraceSeverity.Medium, EventSeverity.Information, 58556499u, 20435027u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server DSP", null, TraceSeverity.Medium, EventSeverity.Information, 58556500u, 20435028u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server File Load", null, TraceSeverity.Medium, EventSeverity.Information, 58556510u, 20435038u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Foundation", null, TraceSeverity.Medium, EventSeverity.Information, 58556501u, 20435029u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Ghost Buster", null, TraceSeverity.Medium, EventSeverity.Information, 58556502u, 20435030u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server JSON", null, TraceSeverity.Medium, EventSeverity.Information, 58556513u, 20435041u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Kernel", null, TraceSeverity.Medium, EventSeverity.Information, 58556503u, 20435031u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Layout Routing", null, TraceSeverity.Medium, EventSeverity.Information, 58556504u, 20435032u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Object Model", null, TraceSeverity.Medium, EventSeverity.Information, 58556509u, 20435037u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Rendering", null, TraceSeverity.Medium, EventSeverity.Information, 58556505u, 20435033u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Shape Sheet", null, TraceSeverity.Medium, EventSeverity.Information, 58556506u, 20435034u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Text", null, TraceSeverity.Medium, EventSeverity.Information, 58556507u, 20435035u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Server Visual Graph", null, TraceSeverity.Medium, EventSeverity.Information, 58556508u, 20435036u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Service", null, TraceSeverity.Medium, EventSeverity.Information, 58556484u, 20435012u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio ShapePanel", null, TraceSeverity.Medium, EventSeverity.Information, 58556491u, 20435019u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio Sync", null, TraceSeverity.Medium, EventSeverity.Information, 58556514u, 20435042u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Visio User Management", null, TraceSeverity.Medium, EventSeverity.Information, 58556486u, 20435014u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("WAC Hosting Interaction", null, TraceSeverity.Medium, EventSeverity.Information, 58556417u, 20434945u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("WAC Persisted Cache Storage", null, TraceSeverity.Medium, EventSeverity.Information, 58556418u, 20434946u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Web Service throttling", null, TraceSeverity.Medium, EventSeverity.Information, 58556450u, 20434978u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Mobile Viewer", null, TraceSeverity.Medium, EventSeverity.Information, 58556449u, 20434977u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Coauthoring", null, TraceSeverity.Medium, EventSeverity.Information, 58556475u, 20435003u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Commenting", null, TraceSeverity.Medium, EventSeverity.Information, 58556459u, 20434987u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Common", null, TraceSeverity.Medium, EventSeverity.Information, 58556477u, 20435005u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Exiting", null, TraceSeverity.Medium, EventSeverity.Information, 58556476u, 20435004u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online File Conversion", null, TraceSeverity.Medium, EventSeverity.Information, 58556434u, 20434962u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online File Locking", null, TraceSeverity.Medium, EventSeverity.Information, 58556474u, 20435002u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online File Open", null, TraceSeverity.Medium, EventSeverity.Information, 58556430u, 20434958u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online File Save", null, TraceSeverity.Medium, EventSeverity.Information, 58556431u, 20434959u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Initialization", null, TraceSeverity.Medium, EventSeverity.Information, 58556432u, 20434960u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Merge", null, TraceSeverity.Medium, EventSeverity.Information, 58556478u, 20435006u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Presence", null, TraceSeverity.Medium, EventSeverity.Information, 58556479u, 20435007u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Rendering", null, TraceSeverity.Medium, EventSeverity.Information, 58556433u, 20434961u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Word Online Viewer", null, TraceSeverity.Medium, EventSeverity.Information, 58556427u, 20434955u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Office Services Infrastructure", 1328742400u, 1328742400u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Browser Uls Logs", null, TraceSeverity.Medium, EventSeverity.Information, 1328775169u, 83046401u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("bUls Beacon", null, TraceSeverity.Medium, EventSeverity.Information, 1328775170u, 83046402u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("bUls Caching Host", null, TraceSeverity.Medium, EventSeverity.Information, 1328775172u, 83046404u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("bUls Client Core", null, TraceSeverity.Medium, EventSeverity.Information, 1328775173u, 83046405u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("bUls Upload Listener", null, TraceSeverity.Medium, EventSeverity.Information, 1328775174u, 83046406u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("bUls Uploader", null, TraceSeverity.Medium, EventSeverity.Information, 1328775171u, 83046403u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Configuration", null, TraceSeverity.Medium, EventSeverity.Information, 1328775178u, 83046410u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Globalization", null, TraceSeverity.Medium, EventSeverity.Information, 1328775182u, 83046414u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Identity", null, TraceSeverity.Medium, EventSeverity.Information, 1328775184u, 83046416u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Performance Tracing", null, TraceSeverity.Medium, EventSeverity.Information, 1328775181u, 83046413u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Office Service Finder", null, TraceSeverity.Medium, EventSeverity.Information, 1328775179u, 83046411u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Services Infrastructure Assert", null, TraceSeverity.Medium, EventSeverity.Information, 1328775177u, 83046409u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Services Infrastructure Br Err", null, TraceSeverity.Medium, EventSeverity.Information, 1328775176u, 83046408u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Services Infrastructure Health", null, TraceSeverity.Medium, EventSeverity.Information, 1328775180u, 83046412u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Services Infrastructure Logging", null, TraceSeverity.Medium, EventSeverity.Information, 1328775175u, 83046407u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unrepresented Portable Log Cats", null, TraceSeverity.Medium, EventSeverity.Information, 1328775183u, 83046415u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("PerformancePoint Service", 2815229952u, 2815229952u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("PerformancePoint Services", null, TraceSeverity.Medium, EventSeverity.Information, 2815262721u, 175951873u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Secure Store Service", 1666449408u, 1666449408u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Secure Store", null, TraceSeverity.Medium, EventSeverity.Information, 1666482177u, 120930305u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("SharePoint Express", 3247505408u, 3247505408u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Generic", null, TraceSeverity.Medium, EventSeverity.Error, 3247538177u, 219746305u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Library", null, TraceSeverity.Medium, EventSeverity.Error, 3247538178u, 219746306u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("SharePoint Portal Server", 2336030720u, 2336030720u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Abstract Entity Instance", null, TraceSeverity.Medium, EventSeverity.Information, 2336063499u, 146001931u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 2336063489u, 146001921u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Announcement Tiles", null, TraceSeverity.Medium, EventSeverity.Information, 2336063568u, 146002000u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Application Registry", null, TraceSeverity.Medium, EventSeverity.Information, 2336063501u, 146001933u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Backward Compatible Administration", null, TraceSeverity.Medium, EventSeverity.Information, 2336063490u, 146001922u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Backward Compatible Site Object Model", null, TraceSeverity.Medium, EventSeverity.Information, 2336063491u, 146001923u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Business Data", null, TraceSeverity.Medium, EventSeverity.Information, 2336063492u, 146001924u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Business Data Field", null, TraceSeverity.Medium, EventSeverity.Information, 2336063517u, 146001949u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Business Data Field Control", null, TraceSeverity.Medium, EventSeverity.Information, 2336063518u, 146001950u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Business Data Synchronizer Job", null, TraceSeverity.Medium, EventSeverity.Information, 2336063519u, 146001951u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Cacheable Webpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063529u, 146001961u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Category Detail", null, TraceSeverity.Medium, EventSeverity.Information, 2336063521u, 146001953u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Category Webpart Toolbar", null, TraceSeverity.Medium, EventSeverity.Information, 2336063537u, 146001969u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Claims Authentication", null, TraceSeverity.Medium, EventSeverity.Information, 2336063551u, 146001983u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Communities", null, TraceSeverity.Medium, EventSeverity.Information, 2336063553u, 146001985u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Content Following", null, TraceSeverity.Medium, EventSeverity.Information, 2336063563u, 146001995u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Excel Profile Page", null, TraceSeverity.Medium, EventSeverity.Information, 2336063522u, 146001954u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Exchange Task Synchronization", null, TraceSeverity.Medium, EventSeverity.Information, 2336063564u, 146001996u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Feed Cache", null, TraceSeverity.Medium, EventSeverity.Information, 2336063561u, 146001993u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Group", null, TraceSeverity.Medium, EventSeverity.Information, 2336063569u, 146002001u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Group Detail Webpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063526u, 146001958u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Item Picker", null, TraceSeverity.Medium, EventSeverity.Information, 2336063545u, 146001977u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Links Checker Job Command Line", null, TraceSeverity.Medium, EventSeverity.Information, 2336063502u, 146001934u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Long Running Operation", null, TraceSeverity.Medium, EventSeverity.Information, 2336063510u, 146001942u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Members Webpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063527u, 146001959u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Microfeeds", null, TraceSeverity.Medium, EventSeverity.Information, 2336063557u, 146001989u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("My Personal Space", null, TraceSeverity.Medium, EventSeverity.Information, 2336063531u, 146001963u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("My Projects", null, TraceSeverity.Medium, EventSeverity.Information, 2336063570u, 146002002u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("My Site Document Library", null, TraceSeverity.Medium, EventSeverity.Information, 2336063558u, 146001990u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("My Tasks Dashboard", null, TraceSeverity.Medium, EventSeverity.Information, 2336063567u, 146001999u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Personal Pages", null, TraceSeverity.Medium, EventSeverity.Information, 2336063538u, 146001970u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Personal Site Instantiation", null, TraceSeverity.Medium, EventSeverity.Information, 2336063560u, 146001992u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Personal Site Upgrade", null, TraceSeverity.Medium, EventSeverity.Information, 2336063562u, 146001994u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Personal Sites", null, TraceSeverity.Medium, EventSeverity.Information, 2336063516u, 146001948u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PointPublishing", null, TraceSeverity.Medium, EventSeverity.Information, 2336063571u, 146002003u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Portal API", null, TraceSeverity.Medium, EventSeverity.Information, 2336063533u, 146001965u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Profile Image Picker", null, TraceSeverity.Medium, EventSeverity.Information, 2336063542u, 146001974u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Profile Property Loader", null, TraceSeverity.Medium, EventSeverity.Information, 2336063543u, 146001975u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Project Discovery", null, TraceSeverity.Medium, EventSeverity.Information, 2336063555u, 146001987u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Quick Links", null, TraceSeverity.Medium, EventSeverity.Information, 2336063534u, 146001966u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Related Groups Webpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063528u, 146001960u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Runtime", null, TraceSeverity.Medium, EventSeverity.Information, 2336063493u, 146001925u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Safe Event Log", null, TraceSeverity.Medium, EventSeverity.Information, 2336063509u, 146001941u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Scorecard Filter Toolpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063524u, 146001956u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Search Boxes", null, TraceSeverity.Medium, EventSeverity.Information, 2336063536u, 146001968u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Directory", null, TraceSeverity.Medium, EventSeverity.Information, 2336063495u, 146001927u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Directory Util", null, TraceSeverity.Medium, EventSeverity.Information, 2336063530u, 146001962u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Mailbox", null, TraceSeverity.Medium, EventSeverity.Information, 2336063556u, 146001988u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Upgrade Utils", null, TraceSeverity.Medium, EventSeverity.Information, 2336063544u, 146001976u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Soap Server Exception", null, TraceSeverity.Medium, EventSeverity.Information, 2336063546u, 146001978u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SPS Crawl", null, TraceSeverity.Medium, EventSeverity.Information, 2336063547u, 146001979u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SPS Exchange Notifications", null, TraceSeverity.Medium, EventSeverity.Information, 2336063552u, 146001984u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SPS People", null, TraceSeverity.Medium, EventSeverity.Information, 2336063549u, 146001981u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Tasks and Tools", null, TraceSeverity.Medium, EventSeverity.Information, 2336063541u, 146001973u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Toolbar", null, TraceSeverity.Medium, EventSeverity.Information, 2336063548u, 146001980u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("User Context Filter Toolpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063525u, 146001957u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("User Profiles", null, TraceSeverity.Medium, EventSeverity.Information, 2336063496u, 146001928u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Web Parts", null, TraceSeverity.Medium, EventSeverity.Information, 2336063497u, 146001929u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Webpart", null, TraceSeverity.Medium, EventSeverity.Information, 2336063535u, 146001967u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Webpart Page", null, TraceSeverity.Medium, EventSeverity.Information, 2336063540u, 146001972u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Work Management Data Model", null, TraceSeverity.Medium, EventSeverity.Information, 2336063566u, 146001998u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Work Management Service", null, TraceSeverity.Medium, EventSeverity.Information, 2336063565u, 146001997u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("SharePoint Server", 3275423744u, 3275423744u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Unknown", null, TraceSeverity.Medium, EventSeverity.Error, 0u, uint.MaxValue, hidden: true, shadow: true),
			new SPDiagnosticsCategory("Audit", null, TraceSeverity.Medium, EventSeverity.Information, 3275456522u, 204713994u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Comand Base Validators", null, TraceSeverity.Medium, EventSeverity.Information, 3275456524u, 204713996u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Command Base", null, TraceSeverity.Medium, EventSeverity.Information, 3275456523u, 204713995u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Database", null, TraceSeverity.Medium, EventSeverity.Information, 3275456538u, 204714010u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Distributed Cache", null, TraceSeverity.Medium, EventSeverity.Information, 3275456544u, 204714016u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Event Throttle", null, TraceSeverity.Medium, EventSeverity.Information, 3275456526u, 204713998u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Feature Push Down Manager", null, TraceSeverity.Medium, EventSeverity.Information, 3275456518u, 204713990u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Federated Directory Adapter", null, TraceSeverity.Medium, EventSeverity.Information, 3275456546u, 204714018u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Federated Directory Core", null, TraceSeverity.Medium, EventSeverity.Information, 3275456545u, 204714017u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("General", null, TraceSeverity.Medium, EventSeverity.Information, 3275456513u, 204713985u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Http Encoding Utility", null, TraceSeverity.Medium, EventSeverity.Information, 3275456527u, 204713999u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Logging Correlation Data", null, TraceSeverity.Medium, EventSeverity.Information, 3275456551u, 71729154u, hidden: false, shadow: true),
			new SPDiagnosticsCategory("Micro Trace", null, TraceSeverity.Medium, EventSeverity.Information, 3275456553u, 71729156u, hidden: false, shadow: true),
			new SPDiagnosticsCategory("My Site Provisioning", null, TraceSeverity.Medium, EventSeverity.Information, 3275456547u, 204714019u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("OpenXml", null, TraceSeverity.Medium, EventSeverity.Information, 3275456517u, 204713989u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Prepare to Move", null, TraceSeverity.Medium, EventSeverity.Information, 3275456531u, 204714003u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Service Timer Job Handler", null, TraceSeverity.Medium, EventSeverity.Information, 3275456519u, 204713991u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Session State Service", null, TraceSeverity.Medium, EventSeverity.Information, 3275456536u, 204714008u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Setup and Upgrade", null, TraceSeverity.Medium, EventSeverity.Information, 3275456514u, 204713986u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Setup Licensing", null, TraceSeverity.Medium, EventSeverity.Information, 3275456520u, 204713992u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Shared Services", null, TraceSeverity.Medium, EventSeverity.Information, 3275456515u, 204713987u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Provisioning", null, TraceSeverity.Medium, EventSeverity.Information, 3275456548u, 204714020u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Social Data", null, TraceSeverity.Medium, EventSeverity.Information, 3275456537u, 204714009u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SP Cache", null, TraceSeverity.Medium, EventSeverity.Information, 3275456541u, 204714013u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SP Cache Config", null, TraceSeverity.Medium, EventSeverity.Information, 3275456542u, 204714014u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("SQM", null, TraceSeverity.Medium, EventSeverity.Information, 3275456552u, 71729155u, hidden: false, shadow: true),
			new SPDiagnosticsCategory("State Service", null, TraceSeverity.Medium, EventSeverity.Information, 3275456540u, 204714012u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Sync Commands", null, TraceSeverity.Medium, EventSeverity.Information, 3275456532u, 204714004u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Taxonomy", null, TraceSeverity.Medium, EventSeverity.Information, 3275456516u, 204713988u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Topology", null, TraceSeverity.Medium, EventSeverity.Information, 3275456539u, 204714011u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Unified Logging Service", null, TraceSeverity.Medium, EventSeverity.Information, 3275456550u, 71729153u, hidden: false, shadow: true),
			new SPDiagnosticsCategory("User Profile", null, TraceSeverity.Medium, EventSeverity.Information, 3275456534u, 204714006u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("User Profile Manager", null, TraceSeverity.Medium, EventSeverity.Information, 3275456535u, 204714007u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("User Profile Monitor", null, TraceSeverity.Medium, EventSeverity.Information, 3275456549u, 204714021u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Workflow Services", null, TraceSeverity.Medium, EventSeverity.Information, 3275456543u, 204714015u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("SharePoint Server Search", 3357933568u, 3357933568u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Admin Audit", null, TraceSeverity.Medium, EventSeverity.Information, 3357966470u, 29626566u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 3357966350u, 29626369u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Advanced Tracing", null, TraceSeverity.Medium, EventSeverity.Information, 3357966394u, 29626473u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Analytics", null, TraceSeverity.Medium, EventSeverity.Information, 3357966472u, 29626568u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("App Model", null, TraceSeverity.Medium, EventSeverity.Information, 3357966479u, 29626576u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Backup", null, TraceSeverity.Medium, EventSeverity.Information, 3357966351u, 29626372u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("CB Common", null, TraceSeverity.Medium, EventSeverity.Information, 3357966352u, 29626373u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Connectors:Exchange", null, TraceSeverity.Medium, EventSeverity.Information, 3357966347u, 29627673u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Connectors:File", null, TraceSeverity.Medium, EventSeverity.Information, 3357966343u, 29627669u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Connectors:Framework", null, TraceSeverity.Medium, EventSeverity.Information, 3357966349u, 29627675u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Connectors:HTTP", null, TraceSeverity.Medium, EventSeverity.Information, 3357966344u, 29627670u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Connectors:Notes", null, TraceSeverity.Medium, EventSeverity.Information, 3357966346u, 29627672u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Connectors:People", null, TraceSeverity.Medium, EventSeverity.Information, 3357966345u, 29627671u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Connectors:SharePoint", null, TraceSeverity.Medium, EventSeverity.Information, 3357966348u, 29627674u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Content Index Server", null, TraceSeverity.Medium, EventSeverity.Information, 3357966452u, 29626543u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Crawler:Azure Plugin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966342u, 29627574u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Crawler:Common", null, TraceSeverity.Medium, EventSeverity.Information, 3357966337u, 29627569u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Crawler:Content Plugin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966340u, 29627572u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Crawler:FilterDaemon", null, TraceSeverity.Medium, EventSeverity.Information, 3357966341u, 29627573u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Crawler:Gatherer Plugin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966338u, 29627570u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Crawler:Gatherer Service", null, TraceSeverity.Medium, EventSeverity.Information, 3357966339u, 29627571u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Discovery", null, TraceSeverity.Medium, EventSeverity.Information, 3357966489u, 29626587u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("DSSLogin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966353u, 29626395u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("EventLog", null, TraceSeverity.Medium, EventSeverity.Information, 3357966354u, 29626399u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Exceptions", null, TraceSeverity.Medium, EventSeverity.Information, 3357966374u, 29626447u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Exchange Integration", null, TraceSeverity.Medium, EventSeverity.Information, 3357966488u, 29626586u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("FaultInjection", null, TraceSeverity.Medium, EventSeverity.Information, 3357966369u, 29626439u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FDComponentSelection", null, TraceSeverity.Medium, EventSeverity.Information, 3357966373u, 29626446u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FDFilter", null, TraceSeverity.Medium, EventSeverity.Information, 3357966376u, 29626449u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FDNoiseWords", null, TraceSeverity.Medium, EventSeverity.Information, 3357966378u, 29626451u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FDProtocolHandlerInternal", null, TraceSeverity.Medium, EventSeverity.Information, 3357966379u, 29626452u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FDProtocolHandlerOutput", null, TraceSeverity.Medium, EventSeverity.Information, 3357966380u, 29626453u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FDWordSink", null, TraceSeverity.Medium, EventSeverity.Information, 3357966389u, 29626462u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FeatureExtractorPlugin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966355u, 29626400u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FTE", null, TraceSeverity.Medium, EventSeverity.Information, 3357966357u, 29626403u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FTEAdmin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966372u, 29626445u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FTEFiles", null, TraceSeverity.Medium, EventSeverity.Information, 3357966375u, 29626448u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FTEIndexingMaps", null, TraceSeverity.Medium, EventSeverity.Information, 3357966377u, 29626450u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("FTEQuery", null, TraceSeverity.Medium, EventSeverity.Information, 3357966381u, 29626454u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("HealthRule", null, TraceSeverity.Medium, EventSeverity.Information, 3357966469u, 29626565u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("IDXPIChunkBuffer", null, TraceSeverity.Medium, EventSeverity.Information, 3357966358u, 29626418u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIDestruction", null, TraceSeverity.Medium, EventSeverity.Information, 3357966359u, 29626419u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIEventLog", null, TraceSeverity.Medium, EventSeverity.Information, 3357966360u, 29626420u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIFTECursor", null, TraceSeverity.Medium, EventSeverity.Information, 3357966361u, 29626421u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIGlobalObjectManager", null, TraceSeverity.Medium, EventSeverity.Information, 3357966362u, 29626422u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIPerfCntr", null, TraceSeverity.Medium, EventSeverity.Information, 3357966363u, 29626423u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIPlugin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966364u, 29626424u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIPropMapper", null, TraceSeverity.Medium, EventSeverity.Information, 3357966365u, 29626425u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIUpgrade", null, TraceSeverity.Medium, EventSeverity.Information, 3357966366u, 29626426u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IDXPIWords", null, TraceSeverity.Medium, EventSeverity.Information, 3357966367u, 29626427u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("IndexerTimeTraces", null, TraceSeverity.Medium, EventSeverity.Information, 3357966458u, 29626554u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("PerfCounter Common", null, TraceSeverity.Medium, EventSeverity.Information, 3357966368u, 29626438u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Query", null, TraceSeverity.Medium, EventSeverity.Information, 3357966370u, 29626443u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Query Processor", null, TraceSeverity.Medium, EventSeverity.Information, 3357966384u, 29626457u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Query Processor (advanced)", null, TraceSeverity.Medium, EventSeverity.Information, 3357966371u, 29626444u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Query Processor Events", null, TraceSeverity.Medium, EventSeverity.Information, 3357966453u, 29626546u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Query Throttling", null, TraceSeverity.Medium, EventSeverity.Information, 3357966486u, 29626584u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("QueryCache", null, TraceSeverity.Medium, EventSeverity.Information, 3357966482u, 29626580u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("QueryComponentSelection", null, TraceSeverity.Medium, EventSeverity.Information, 3357966382u, 29626455u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("QueryNoise", null, TraceSeverity.Medium, EventSeverity.Information, 3357966383u, 29626456u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("QueryRange", null, TraceSeverity.Medium, EventSeverity.Information, 3357966385u, 29626458u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("QueryRank", null, TraceSeverity.Medium, EventSeverity.Information, 3357966386u, 29626459u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("QueryThesaurus", null, TraceSeverity.Medium, EventSeverity.Information, 3357966387u, 29626460u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("QueryWords", null, TraceSeverity.Medium, EventSeverity.Information, 3357966388u, 29626461u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("RichErrorReporting", null, TraceSeverity.Medium, EventSeverity.Information, 3357966390u, 29626463u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("ScopesCompilation", null, TraceSeverity.Medium, EventSeverity.Information, 3357966391u, 29626466u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("ScopesPlugin", null, TraceSeverity.Medium, EventSeverity.Information, 3357966392u, 29626467u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("ScopesQuery", null, TraceSeverity.Medium, EventSeverity.Information, 3357966393u, 29626468u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Search Featurization", null, TraceSeverity.Medium, EventSeverity.Information, 3357966356u, 29626401u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Search foundation common task", null, TraceSeverity.Medium, EventSeverity.Information, 3357966475u, 29626571u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Search service events", null, TraceSeverity.Medium, EventSeverity.Information, 3357966451u, 29626541u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tenant Graph Api", null, TraceSeverity.Medium, EventSeverity.Information, 3357966490u, 29626588u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Tripoli BigTable", null, TraceSeverity.Medium, EventSeverity.Information, 3357966395u, 29626475u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli BitStm", null, TraceSeverity.Medium, EventSeverity.Information, 3357966396u, 29626476u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Cat", null, TraceSeverity.Medium, EventSeverity.Information, 3357966397u, 29626477u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Content Index", null, TraceSeverity.Medium, EventSeverity.Information, 3357966398u, 29626478u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli CU", null, TraceSeverity.Medium, EventSeverity.Information, 3357966399u, 29626479u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Cursor", null, TraceSeverity.Medium, EventSeverity.Information, 3357966400u, 29626480u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli DocSum", null, TraceSeverity.Medium, EventSeverity.Information, 3357966401u, 29626481u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Exceptions", null, TraceSeverity.Medium, EventSeverity.Information, 3357966402u, 29626482u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Falloc", null, TraceSeverity.Medium, EventSeverity.Information, 3357966403u, 29626483u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Filter", null, TraceSeverity.Medium, EventSeverity.Information, 3357966404u, 29626484u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Filter Registration", null, TraceSeverity.Medium, EventSeverity.Information, 3357966405u, 29626485u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli FilterWids", null, TraceSeverity.Medium, EventSeverity.Information, 3357966406u, 29626486u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli FindFirst", null, TraceSeverity.Medium, EventSeverity.Information, 3357966407u, 29626487u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Fresh List", null, TraceSeverity.Medium, EventSeverity.Information, 3357966408u, 29626489u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli FSNotify", null, TraceSeverity.Medium, EventSeverity.Information, 3357966409u, 29626490u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Heap", null, TraceSeverity.Medium, EventSeverity.Information, 3357966410u, 29626491u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Key Maker", null, TraceSeverity.Medium, EventSeverity.Information, 3357966411u, 29626493u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli KeyList", null, TraceSeverity.Medium, EventSeverity.Information, 3357966412u, 29626494u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli MergeLog", null, TraceSeverity.Medium, EventSeverity.Information, 3357966413u, 29626495u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Noise", null, TraceSeverity.Medium, EventSeverity.Information, 3357966414u, 29626496u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Normalize", null, TraceSeverity.Medium, EventSeverity.Information, 3357966415u, 29626497u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Parse", null, TraceSeverity.Medium, EventSeverity.Information, 3357966416u, 29626498u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli PComp", null, TraceSeverity.Medium, EventSeverity.Information, 3357966417u, 29626499u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli PDir", null, TraceSeverity.Medium, EventSeverity.Information, 3357966418u, 29626500u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Pending", null, TraceSeverity.Medium, EventSeverity.Information, 3357966419u, 29626501u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Perf", null, TraceSeverity.Medium, EventSeverity.Information, 3357966420u, 29626502u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli PidTable", null, TraceSeverity.Medium, EventSeverity.Information, 3357966421u, 29626503u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli PropStore", null, TraceSeverity.Medium, EventSeverity.Information, 3357966422u, 29626504u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli PropTime", null, TraceSeverity.Medium, EventSeverity.Information, 3357966423u, 29626505u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Proxy", null, TraceSeverity.Medium, EventSeverity.Information, 3357966424u, 29626506u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Query", null, TraceSeverity.Medium, EventSeverity.Information, 3357966425u, 29626507u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli QUtil", null, TraceSeverity.Medium, EventSeverity.Information, 3357966426u, 29626508u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Range Query", null, TraceSeverity.Medium, EventSeverity.Information, 3357966427u, 29626509u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Regex", null, TraceSeverity.Medium, EventSeverity.Information, 3357966428u, 29626510u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Results", null, TraceSeverity.Medium, EventSeverity.Information, 3357966429u, 29626511u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli RowTime", null, TraceSeverity.Medium, EventSeverity.Information, 3357966430u, 29626512u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli SecStore", null, TraceSeverity.Medium, EventSeverity.Information, 3357966431u, 29626513u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Srch", null, TraceSeverity.Medium, EventSeverity.Information, 3357966432u, 29626514u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Thesaurus", null, TraceSeverity.Medium, EventSeverity.Information, 3357966433u, 29626515u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli VA", null, TraceSeverity.Medium, EventSeverity.Information, 3357966434u, 29626517u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli WidList", null, TraceSeverity.Medium, EventSeverity.Information, 3357966435u, 29626518u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Words", null, TraceSeverity.Medium, EventSeverity.Information, 3357966436u, 29626519u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli Workids", null, TraceSeverity.Medium, EventSeverity.Information, 3357966437u, 29626520u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Tripoli YACC", null, TraceSeverity.Medium, EventSeverity.Information, 3357966438u, 29626521u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("TripoliBufferCache", null, TraceSeverity.Medium, EventSeverity.Information, 3357966439u, 29626522u, hidden: true, shadow: false),
			new SPDiagnosticsCategory("Used Component", null, TraceSeverity.Medium, EventSeverity.Information, 3357966440u, 29626523u, hidden: true, shadow: false)
		});
		yield return new SPDiagnosticsArea("SharePoint Translation Services", 3366518784u, 3366518784u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 3366551561u, 210407433u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Backup and Restore", null, TraceSeverity.Medium, EventSeverity.Information, 3366551559u, 210407431u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Configuration", null, TraceSeverity.Medium, EventSeverity.Information, 3366551557u, 210407429u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Database", null, TraceSeverity.Medium, EventSeverity.Information, 3366551558u, 210407430u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Document Parsing", null, TraceSeverity.Medium, EventSeverity.Information, 3366551562u, 210407434u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("General", null, TraceSeverity.Medium, EventSeverity.Information, 3366551553u, 210407425u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Machine Translation", null, TraceSeverity.Medium, EventSeverity.Information, 3366551563u, 210407435u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Object Model", null, TraceSeverity.Medium, EventSeverity.Information, 3366551555u, 210407427u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerShell", null, TraceSeverity.Medium, EventSeverity.Information, 3366551560u, 210407432u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Service", null, TraceSeverity.Medium, EventSeverity.Information, 3366551556u, 210407428u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Synchronous Job", null, TraceSeverity.Medium, EventSeverity.Information, 3366551564u, 210407436u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Timer Job", null, TraceSeverity.Medium, EventSeverity.Information, 3366551554u, 210407426u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Translation", null, TraceSeverity.Medium, EventSeverity.Information, 3366551565u, 210407437u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Visio Graphics Service", 683343872u, 683343872u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 683376641u, 59486209u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Data Connection", null, TraceSeverity.Medium, EventSeverity.Information, 683376642u, 59486210u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("File Handler", null, TraceSeverity.Medium, EventSeverity.Information, 683376643u, 59486211u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Graphics Service", null, TraceSeverity.Medium, EventSeverity.Information, 683376647u, 59486215u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Parser", null, TraceSeverity.Medium, EventSeverity.Information, 683376652u, 59486220u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Recalculation", null, TraceSeverity.Medium, EventSeverity.Information, 683376651u, 59486219u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Refresh", null, TraceSeverity.Medium, EventSeverity.Information, 683376645u, 59486213u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Rendering diagram model", null, TraceSeverity.Medium, EventSeverity.Information, 683376649u, 59486217u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Server object model", null, TraceSeverity.Medium, EventSeverity.Information, 683376650u, 59486218u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Web Access", null, TraceSeverity.Medium, EventSeverity.Information, 683376648u, 59486216u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Web Content Management", 18415616u, 18415616u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Asset Library", null, TraceSeverity.Medium, EventSeverity.Information, 18448391u, 1150983u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("CMIS Connectors", null, TraceSeverity.Medium, EventSeverity.Information, 18448392u, 1150984u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Content Deployment", null, TraceSeverity.Medium, EventSeverity.Information, 18448386u, 1150978u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Microsoft Content Management Server 2002 Migration", null, TraceSeverity.Medium, EventSeverity.Information, 18448387u, 1150979u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Publishing", null, TraceSeverity.Medium, EventSeverity.Information, 18448389u, 1150981u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Publishing Cache", null, TraceSeverity.Medium, EventSeverity.Information, 18448385u, 1150977u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Publishing Provisioning", null, TraceSeverity.Medium, EventSeverity.Information, 18448388u, 1150980u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Site Management", null, TraceSeverity.Medium, EventSeverity.Information, 18448390u, 1150982u, hidden: false, shadow: false)
		});
		yield return new SPDiagnosticsArea("Word Automation Services", 3309568000u, 3309568000u, hidden: false, new List<SPDiagnosticsCategory>
		{
			new SPDiagnosticsCategory("Administration", null, TraceSeverity.Medium, EventSeverity.Information, 3309600777u, 206848009u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Backup and Restore", null, TraceSeverity.Medium, EventSeverity.Information, 3309600775u, 206848007u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Configuration", null, TraceSeverity.Medium, EventSeverity.Information, 3309600773u, 206848005u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Database", null, TraceSeverity.Medium, EventSeverity.Information, 3309600774u, 206848006u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("General", null, TraceSeverity.Medium, EventSeverity.Information, 3309600769u, 206848001u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Object Model", null, TraceSeverity.Medium, EventSeverity.Information, 3309600771u, 206848003u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("PowerShell", null, TraceSeverity.Medium, EventSeverity.Information, 3309600776u, 206848008u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Service", null, TraceSeverity.Medium, EventSeverity.Information, 3309600772u, 206848004u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Synchronous Conversion", null, TraceSeverity.Medium, EventSeverity.Information, 3309600778u, 206848010u, hidden: false, shadow: false),
			new SPDiagnosticsCategory("Timer Job", null, TraceSeverity.Medium, EventSeverity.Information, 3309600770u, 206848002u, hidden: false, shadow: false)
		});
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public DiagnosticsService()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="parent"></param>
	public DiagnosticsService(string name, SPFarm parent)
		: base(name, parent)
	{
		AutoProvision = true;
	}

	private static string GetResourceDllFromProviderGuid(Guid eventPublisher)
	{
		string keyName = string.Format(CultureInfo.InvariantCulture, "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\WINEVT\\Publishers\\{0:B}", new object[1] { eventPublisher });
		return Registry.GetValue(keyName, "MessageFileName", null) as string;
	}

	public static DiagnosticsService LocalToFarm(SPFarm farm)
	{
		return SPDiagnosticsServiceBase.GetLocalToFarm<DiagnosticsService>(farm);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override void Update()
	{
		ULS.SendTraceTag(1664185977u, ULSCat.msoulscat_ULS, ULSTraceLevel.Verbose, "In {0}.Update", GetType());
		base.Update();
		PushToRegistry(this, skipLogLocation: true);
		if (base.Farm.TimerService.Instances.Count > 1)
		{
			CreateTimerJob();
		}
		GC.Collect(GC.MaxGeneration, GCCollectionMode.Forced);
		ULS.SendTraceTag(1664185978u, ULSCat.msoulscat_ULS, ULSTraceLevel.Verbose, "Leaving {0}.Update", GetType());
	}

	private void ConstructEventTraceConfig(byte[] traceConfig, byte[] eventConfig, IList<SPDiagnosticsServiceBase> diagnosticsServices)
	{
		Dictionary<ushort, IDictionary<ushort, SPDiagnosticsCategory>> dictionary = new Dictionary<ushort, IDictionary<ushort, SPDiagnosticsCategory>>();
		Dictionary<ushort, ushort> dictionary2 = new Dictionary<ushort, ushort>();
		bool flag = false;
		checked
		{
			foreach (SPDiagnosticsServiceBase diagnosticsService in diagnosticsServices)
			{
				foreach (SPDiagnosticsArea area in diagnosticsService.Areas)
				{
					foreach (SPDiagnosticsCategory category in area.Categories)
					{
						ULS.SendTraceTag(4577363u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Setting area '{0}', category '{1}' for service '{2}'({3}) trace level to '{4}'.", area.Name, category.Name, diagnosticsService.TypeName, diagnosticsService.GetType().ToString(), category.TraceSeverity.ToString());
						if (category.Id == uint.MaxValue && string.Compare(category.Name, "Unknown", StringComparison.OrdinalIgnoreCase) == 0)
						{
							traceConfig[0] = (byte)TraceSeverityToULSTraceSeverity(category.TraceSeverity);
							eventConfig[0] = (byte)EventSeverityToULSEventSeverity(category.EventSeverity);
							flag = true;
							continue;
						}
						uint id = category.Id;
						ushort key = (ushort)((id & 0xFFFF000) >> 12);
						ushort num = (ushort)(id & 0xFFF);
						if (!dictionary.ContainsKey(key))
						{
							dictionary[key] = new Dictionary<ushort, SPDiagnosticsCategory>();
							dictionary2[key] = num;
						}
						if (num > dictionary2[key])
						{
							dictionary2[key] = num;
						}
						dictionary[key].Add(num, category);
					}
				}
			}
			if (!flag)
			{
				traceConfig[0] = (byte)TraceSeverityToULSTraceSeverity(TraceSeverity.Verbose);
				eventConfig[0] = (byte)EventSeverityToULSEventSeverity(EventSeverity.Verbose);
			}
			int num2 = 1;
			foreach (ushort key2 in dictionary.Keys)
			{
				if (num2 >= MAX_THROTTLLING_CONFIG_SIZE - 4)
				{
					ULS.SendTraceTag(1664186160u, ULSCat.msoulscat_ULS, ULSTraceLevel.Unexpected, "Throttling config max size exceeded.");
					break;
				}
				traceConfig[num2] = (byte)(key2 & 0xFF);
				eventConfig[num2] = traceConfig[num2];
				num2++;
				traceConfig[num2] = (byte)((key2 & 0xFF00) >> 8);
				eventConfig[num2] = traceConfig[num2];
				num2++;
				ushort num3 = (ushort)(dictionary2[key2] + 1);
				traceConfig[num2] = (byte)(num3 & 0xFF);
				eventConfig[num2] = traceConfig[num2];
				num2++;
				traceConfig[num2] = (byte)((num3 & 0xFF00) >> 8);
				eventConfig[num2] = traceConfig[num2];
				num2++;
				if (num2 >= MAX_THROTTLLING_CONFIG_SIZE - num3)
				{
					ULS.SendTraceTag(1664186161u, ULSCat.msoulscat_ULS, ULSTraceLevel.Unexpected, "Throttling config max size exceeded.");
					break;
				}
				IDictionary<ushort, SPDiagnosticsCategory> dictionary3 = dictionary[key2];
				for (ushort num4 = 0; num4 < num3; num4 = (ushort)unchecked((int)checked(unchecked((uint)num4) + 1u)))
				{
					if (dictionary3.ContainsKey(num4))
					{
						SPDiagnosticsCategory sPDiagnosticsCategory = dictionary3[num4];
						traceConfig[num2] = (byte)TraceSeverityToULSTraceSeverity(sPDiagnosticsCategory.TraceSeverity);
						eventConfig[num2] = (byte)EventSeverityToULSEventSeverity(sPDiagnosticsCategory.EventSeverity);
					}
					else
					{
						traceConfig[num2] = 0;
						eventConfig[num2] = 0;
					}
					num2++;
				}
			}
		}
	}

	private static ULSEventSeverity EventSeverityToULSEventSeverity(EventSeverity sev)
	{
		switch (sev)
		{
		case EventSeverity.None:
			return (ULSEventSeverity)0;
		case EventSeverity.ErrorServiceUnavailable:
		case EventSeverity.ErrorSecurityBreach:
		case EventSeverity.ErrorCritical:
			return ULSEventSeverity.Critical;
		case EventSeverity.Error:
			return ULSEventSeverity.Error;
		case EventSeverity.Warning:
		case EventSeverity.FailureAudit:
			return ULSEventSeverity.Warning;
		case EventSeverity.SuccessAudit:
		case EventSeverity.Information:
			return ULSEventSeverity.Informational;
		default:
			return ULSEventSeverity.Verbose;
		}
	}

	internal static ULSTraceLevel TraceSeverityToULSTraceSeverity(TraceSeverity traceSeverity)
	{
		return traceSeverity switch
		{
			TraceSeverity.None => (ULSTraceLevel)0, 
			TraceSeverity.Unexpected => ULSTraceLevel.Unexpected, 
			TraceSeverity.Monitorable => ULSTraceLevel.Monitorable, 
			TraceSeverity.High => ULSTraceLevel.High, 
			TraceSeverity.Medium => ULSTraceLevel.Medium, 
			TraceSeverity.Verbose => ULSTraceLevel.Verbose, 
			TraceSeverity.VerboseEx => ULSTraceLevel.VerboseEx, 
			_ => ULSTraceLevel.Verbose, 
		};
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public void CreateTimerJob()
	{
		checked
		{
			lock (s_lock)
			{
				bool flag = false;
				int num = 0;
				while (!flag)
				{
					try
					{
						DiagnosticsServiceTimerJobDefinition value = base.Farm.TimerService.JobDefinitions.GetValue<DiagnosticsServiceTimerJobDefinition>("DiagnosticsServiceTimerJobDefinition");
						if (value != null)
						{
							value.Delete();
						}
					}
					catch (ArgumentException)
					{
					}
					try
					{
						DiagnosticsServiceTimerJobDefinition diagnosticsServiceTimerJobDefinition = new DiagnosticsServiceTimerJobDefinition("DiagnosticsServiceTimerJobDefinition", base.Farm.TimerService);
						diagnosticsServiceTimerJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now);
						diagnosticsServiceTimerJobDefinition.Update();
						flag = true;
					}
					catch (SPDuplicateObjectException ex2)
					{
						ULS.SendTraceTag(2174991u, ULSCat.msoulscat_ULS, ULSTraceLevel.High, "Scheduling DiagnosticsService Timer Job failed. {0}", ex2.ToString());
					}
					catch (SPDeletedConcurrencyException ex3)
					{
						ULS.SendTraceTag(2174992u, ULSCat.msoulscat_ULS, ULSTraceLevel.High, "Scheduling DiagnosticsService Timer Job failed. {0}", ex3.ToString());
					}
					if (!flag)
					{
						if (++num > 50)
						{
							ULS.SendTraceTag(2174993u, ULSCat.msoulscat_ULS, ULSTraceLevel.High, "Retry count for scheduling DiagnosticsService Timer Job hit maximum count {0}. Retrying stopped and throwing an SPException.", 50.ToString(CultureInfo.CurrentCulture));
							throw new SPException(SPResource.GetString("FailedToScheduleDiagnosticsServiceTimerJob"));
						}
						Thread.Sleep(500 * num);
						ULS.SendTraceTag(2174994u, ULSCat.msoulscat_ULS, ULSTraceLevel.High, "Retrying (attempt {0}) scheduling DiagnosticsService Timer Job", num.ToString(CultureInfo.CurrentCulture));
					}
				}
				ULS.SendTraceTag(1664186162u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Successfully scheduled DiagnosticsService Timer Job");
			}
		}
	}

	private static void PushToRegistry(DiagnosticsService diagnosticsConfig, bool skipLogLocation)
	{
		ULS.SendTraceTag(4577364u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Pushing config to registry");
		if (diagnosticsConfig == null)
		{
			return;
		}
		string subkey = "SOFTWARE\\Microsoft\\Office Server\\16.0";
		try
		{
			byte[] array = new byte[MAX_THROTTLLING_CONFIG_SIZE];
			byte[] array2 = new byte[MAX_THROTTLLING_CONFIG_SIZE];
			List<SPDiagnosticsServiceBase> list = new List<SPDiagnosticsServiceBase>();
			list.Add(diagnosticsConfig);
			diagnosticsConfig.ConstructEventTraceConfig(array2, array, list);
			using RegistryKey registryKey = Registry.LocalMachine.CreateSubKey(subkey);
			if (registryKey == null)
			{
				return;
			}
			registryKey.SetValue("EventThreshold", array, RegistryValueKind.Binary);
			registryKey.SetValue("TraceThreshold", array2, RegistryValueKind.Binary);
			SPDiagnosticsService local = SPDiagnosticsService.Local;
			if (local != null)
			{
				registryKey.SetValue("FloodProtectionEnabled", local.EventLogFloodProtectionEnabled, RegistryValueKind.DWord);
				registryKey.SetValue("FloodProtectionThreshold", local.EventLogFloodProtectionThreshold, RegistryValueKind.DWord);
				registryKey.SetValue("FloodProtectionTriggerPeriod", local.EventLogFloodProtectionTriggerPeriod, RegistryValueKind.DWord);
				registryKey.SetValue("FloodProtectionQuietPeriod", local.EventLogFloodProtectionQuietPeriod, RegistryValueKind.DWord);
				registryKey.SetValue("FloodProtectionNotifyInterval", local.EventLogFloodProtectionNotifyInterval, RegistryValueKind.DWord);
				registryKey.SetValue("WatsonEnabled", local.ErrorReportingEnabled, RegistryValueKind.DWord);
				registryKey.SetValue("DownloadErrorReportingUpdates", local.DownloadErrorReportingUpdates, RegistryValueKind.DWord);
				using RegistryKey registryKey2 = registryKey.CreateSubKey("Diagnostics");
				if (registryKey2 != null)
				{
					registryKey2.SetValue("QMEnable", local.CEIPEnabled, RegistryValueKind.DWord);
					SPFarm farm = diagnosticsConfig.Farm;
					if (farm != null)
					{
						registryKey2.SetValue("UID", farm.Id.ToByteArray(), RegistryValueKind.Binary);
					}
				}
			}
			ULS.SendTraceTag(1664186163u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Successfully saved {0} config.", diagnosticsConfig.GetType());
		}
		catch (SecurityException ex)
		{
			ULS.SendTraceTag(4577365u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "SecurityException trying to save {0} config: {1}", diagnosticsConfig.GetType(), ex.ToString());
		}
		catch (UnauthorizedAccessException ex2)
		{
			ULS.SendTraceTag(1664186164u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Unable to access registry to save {0} config: {1}", diagnosticsConfig.GetType(), ex2.ToString());
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(4577366u, ULSCat.msoulscat_ULS, ULSTraceLevel.Medium, "Unexpected exception saving {0} config: {1}", diagnosticsConfig.GetType(), ex3.ToString());
			throw;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[Obsolete("Use SPDiagnosticsServiceBase.Categories")]
	public IEnumerable<IDiagnosticsLevel> GetItems()
	{
		foreach (SPDiagnosticsArea area in base.Areas)
		{
			foreach (SPDiagnosticsCategory category in area.Categories)
			{
				yield return category;
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="key"></param>
	/// <param name="traceSeverity"></param>
	/// <param name="eventSeverity"></param>
	[Obsolete("directly modify severities on SPDiagnosticsCategory")]
	public void SetItem(int key, TraceSeverity traceSeverity, EventSeverity eventSeverity)
	{
		SPDiagnosticsCategory sPDiagnosticsCategory = null;
		foreach (SPDiagnosticsArea area in base.Areas)
		{
			sPDiagnosticsCategory = area.Categories[checked((uint)key)];
			if (sPDiagnosticsCategory != null)
			{
				break;
			}
		}
		if (sPDiagnosticsCategory != null)
		{
			sPDiagnosticsCategory.TraceSeverity = traceSeverity;
			sPDiagnosticsCategory.EventSeverity = eventSeverity;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item"></param>
	/// <param name="traceSeverity"></param>
	/// <param name="eventSeverity"></param>
	[Obsolete("directly modify severities on SPDiagnosticsCategory")]
	public void SetItem(IDiagnosticsLevel item, TraceSeverity traceSeverity, EventSeverity eventSeverity)
	{
		if (item != null)
		{
			IDiagnosticsLevel item2 = GetItem(item.Id);
			if (item2 != null)
			{
				item2.TraceSeverity = traceSeverity;
				item2.EventSeverity = eventSeverity;
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="item"></param>
	[Obsolete("directly modify severities on SPDiagnosticsCategory")]
	public void ResetItem(IDiagnosticsLevel item)
	{
		if (item != null && GetItem(item.Id) is SPDiagnosticsCategory sPDiagnosticsCategory)
		{
			sPDiagnosticsCategory.ResetToDefaults();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="key"></param>
	[Obsolete("directly modify severities on SPDiagnosticsCategory")]
	public void ResetItem(int key)
	{
		if (GetItem(key) is SPDiagnosticsCategory sPDiagnosticsCategory)
		{
			sPDiagnosticsCategory.ResetToDefaults();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	[Obsolete("Use SPDiagnosticsServiceBase.Categories")]
	public IDiagnosticsLevel GetItem(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		foreach (SPDiagnosticsArea area in base.Areas)
		{
			foreach (SPDiagnosticsCategory category in area.Categories)
			{
				if (string.Compare(name, category.Name, StringComparison.OrdinalIgnoreCase) == 0 || string.Compare(name, category.LocalizedName, StringComparison.OrdinalIgnoreCase) == 0)
				{
					return category;
				}
			}
		}
		return null;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="key"></param>
	[Obsolete("Use SPDiagnosticsServiceBase.Categories")]
	public IDiagnosticsLevel GetItem(int key)
	{
		foreach (SPDiagnosticsArea area in base.Areas)
		{
			SPDiagnosticsCategory sPDiagnosticsCategory = area.Categories[checked((uint)key)];
			if (sPDiagnosticsCategory != null)
			{
				return sPDiagnosticsCategory;
			}
		}
		return null;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override void Provision()
	{
		string text = Registry.GetValue("HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Office Server\\16.0", "LogPath", null) as string;
		if (text != null)
		{
			try
			{
				text = Environment.ExpandEnvironmentVariables(text);
				if (!Directory.Exists(text))
				{
					Directory.CreateDirectory(text);
				}
				DirectoryInfo directoryInfo = new DirectoryInfo(text);
				DirectorySecurity accessControl = directoryInfo.GetAccessControl();
				if (!accessControl.AreAccessRulesCanonical)
				{
					CanonicalizeAcl(accessControl);
				}
				accessControl.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
				accessControl.SetAccessRule(new FileSystemAccessRule("WSS_WPG", FileSystemRights.Modify, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
				accessControl.SetAccessRule(new FileSystemAccessRule("WSS_ADMIN_WPG", FileSystemRights.Modify, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
				accessControl.SetAccessRule(new FileSystemAccessRule("WSS_RESTRICTED_WPG_V4", FileSystemRights.Modify, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
				accessControl.SetAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null), FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
				accessControl.SetAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null), FileSystemRights.Modify, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
				directoryInfo.SetAccessControl(accessControl);
			}
			catch (UnauthorizedAccessException)
			{
				ULS.ShipAssertTag(1664186165u, ULSCat.msoulscat_ULS, false, "Cannot edit the ACL for current directory {0}", text);
			}
		}
		PushToRegistry(this, skipLogLocation: false);
		base.Provision();
	}

	private static void CanonicalizeAcl<T>(T passedAcl) where T : FileSystemSecurity, new()
	{
		T val = new T();
		Type typeFromHandle = typeof(SecurityIdentifier);
		foreach (FileSystemAccessRule accessRule in passedAcl.GetAccessRules(includeExplicit: true, includeInherited: true, typeFromHandle))
		{
			val.AddAccessRule(accessRule);
		}
		string securityDescriptorSddlForm = val.GetSecurityDescriptorSddlForm(AccessControlSections.Access);
		passedAcl.SetSecurityDescriptorSddlForm(securityDescriptorSddlForm, AccessControlSections.Access);
	}
}
