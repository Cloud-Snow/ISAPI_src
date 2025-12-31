using System;
using System.Collections.Generic;
using System.DirectoryServices.ActiveDirectory;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Security;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPOIncidentsDetectionJob : SPFirstAvailableServiceJobDefinition
{
	internal const string GetEventsForServiceInfrastructureMethod = "GetEventsForServiceInfrastructure";

	internal const string ServiceName = "SharePoint";

	[Persisted]
	internal bool fActiveSPOIncident;

	internal static bool? fActiveSPOIncidentCached;

	internal static readonly string TenantAdminServiceDashboardUrl;

	internal static readonly string ServiceHealthDashboardUrl;

	[Persisted]
	internal string CertificateThumbprint;

	[Persisted]
	internal int SPOFarmId;

	[Persisted]
	private bool m_IsDatacenterEnvironment;

	private static SPMinuteSchedule ActiveIncidentSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 1;
			return sPMinuteSchedule;
		}
	}

	private static SPMinuteSchedule RegularJobSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 15;
			return sPMinuteSchedule;
		}
	}

	internal bool IsDatacenterEnvironment => m_IsDatacenterEnvironment;

	public override string DisplayName => SPResource.GetString("SPOIncidentDetectionJobTitle");

	public override string Description => SPResource.GetString("SPOIncidentDetectionJobDescription");

	static SPOIncidentsDetectionJob()
	{
		string name = Domain.GetComputerDomain().Name;
		if (name.StartsWith("YLOPPE", StringComparison.OrdinalIgnoreCase))
		{
			TenantAdminServiceDashboardUrl = "https://portal.microsoftonline.com/ServiceStatus/ServiceStatus.aspx";
			ServiceHealthDashboardUrl = "https://office365servicehealthcommunications-edog.cloudapp.net/gadget/shdtenantcommunications.svc";
		}
		else if (name.StartsWith("YLO001", StringComparison.OrdinalIgnoreCase))
		{
			TenantAdminServiceDashboardUrl = "https://portal.ccsctp.com/ServiceStatus/ServiceStatus.aspx";
			ServiceHealthDashboardUrl = "https://office365servicehealthcommunications.cloudapp.net/gadget/shdtenantcommunications.svc";
		}
		else
		{
			ServiceHealthDashboardUrl = null;
			TenantAdminServiceDashboardUrl = "https://portal.microsoftonline.com/ServiceStatus/ServiceStatus.aspx";
		}
		fActiveSPOIncidentCached = null;
	}

	public SPOIncidentsDetectionJob()
	{
		ULS.SendTraceTag(5834074u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.ctor: (default constructor)");
	}

	public SPOIncidentsDetectionJob(SPTimerService timer_service)
		: base("job-spo-incident-detection", timer_service)
	{
		ULS.SendTraceTag(5834075u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.ctor: (SPTimerService timer_service)");
		bool isDisabled = false;
		SPFarm farm = timer_service.Farm;
		string value = farm.InitializationSettings.GetValue<string>("Deployment_TargetEnvironment");
		ULS.SendTraceTag(5834076u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.ctor: this_environment={0}", value);
		SPOFarmId = farm.InitializationSettings.GetValue<int>("GridFarmId");
		ULS.SendTraceTag(5834077u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.ctor: SPOFarmId={0}", SPOFarmId.ToString());
		base.Schedule = RegularJobSchedule;
		if (string.IsNullOrEmpty(value))
		{
			ULS.SendTraceTag(5809227u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "SPOIncidentsDetectionJob.ctor: Failed to find target environment. Possibly a bug, since this constructor should only be called for non-empty target environment. Disabling the job.");
			base.IsDisabled = true;
			return;
		}
		m_IsDatacenterEnvironment = value.Equals("DataCenter", StringComparison.OrdinalIgnoreCase);
		ULS.SendTraceTag(5809228u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.ctor: IsDatacenterEnvironment = {0}, this_environment = {1}", IsDatacenterEnvironment, value);
		CertificateThumbprint = farm.InitializationSettings.GetValue<string>("Security_ServiceHealthDashboardCertThumbprint");
		if (string.IsNullOrEmpty(CertificateThumbprint))
		{
			ULS.SendTraceTag(5247367u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "SPOIncidentsDetectionJob.ctor: Failed to find certificate to connect to Service Health Dashboard. Thumbprint data in unattend.txt is missing.");
			isDisabled = IsDatacenterEnvironment;
		}
		if (string.IsNullOrEmpty(TenantAdminServiceDashboardUrl) || string.IsNullOrEmpty(ServiceHealthDashboardUrl))
		{
			isDisabled = IsDatacenterEnvironment;
		}
		base.IsDisabled = isDisabled;
		ULS.SendTraceTag(5247368u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.ctor: SPOIncidentsDetection job's IsDisabled property is set to {0}", base.IsDisabled);
	}

	public override void Execute(SPJobState jobState)
	{
		ULS.SendTraceTag(5834078u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.Execute: Printing state. fActiveSPOIncident={0}, fActiveSPOIncidentCached={1}, TenantAdminServiceDashboardUrl={2}, ServiceHealthDashboardUrl={3}, CertificateThumbprint={4}, SPOFarmId={5}, IsDatacenterEnvironment={6}, IsDisabled={7}", fActiveSPOIncident, fActiveSPOIncidentCached, TenantAdminServiceDashboardUrl, ServiceHealthDashboardUrl, CertificateThumbprint, SPOFarmId, IsDatacenterEnvironment, base.IsDisabled);
		ULS.SendTraceTag(5247369u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.Execute: Start Execute method of SPOIncidentsDetectionJob with active incident status: {0}", fActiveSPOIncident);
		bool flag = false;
		bool? flag2 = (fActiveSPOIncidentCached = (fActiveSPOIncident = flag));
		if (flag2.Value)
		{
			UpdateSchedule(ActiveIncidentSchedule);
		}
		else
		{
			UpdateSchedule(RegularJobSchedule);
		}
		ULS.SendTraceTag(5247370u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.Execute: Finish Execute method of SPOIncidentsDetectionJob with active incident status: {0}", fActiveSPOIncident);
	}

	protected override void OnDeserialization()
	{
		base.OnDeserialization();
		fActiveSPOIncidentCached = fActiveSPOIncident;
	}

	private void UpdateSchedule(SPMinuteSchedule newSchedule)
	{
		if (base.Schedule.ToString() != newSchedule.ToString())
		{
			base.Schedule = newSchedule;
			Update();
		}
	}

	internal static bool IsSPOIncidentActive(bool isDatacenter, string certificateThumbprint, string serviceHealthDashboardUrl, string getEventsForServiceMethod, string serviceName, int farmId, bool currentIncidentStatus)
	{
		bool result = false;
		try
		{
			ULS.SendTraceTag(5768787u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.IsSPOIncidentActive: Checking if an active incident exists with parameters: isDatacenter - {0}, certificateThumbprint - {1}, serviceHealthDashboardUrl - {2}, getEventsForServiceMethod - {3}, serviceName - {4}, farmId - {5}, currentIncidentStatus - {6}", isDatacenter, certificateThumbprint, serviceHealthDashboardUrl, getEventsForServiceMethod, serviceName, farmId, currentIncidentStatus);
			if (isDatacenter)
			{
				X509Certificate x509Certificate = SPUtility.FindCertificateByThumbprint(StoreName.My, certificateThumbprint);
				if (x509Certificate == null)
				{
					ULS.SendTraceTag(5247371u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "SPOIncidentsDetectionJob.IsSPOIncidentActive: Unable to find certificate in the local store by the thumbprint: {0}", certificateThumbprint);
					return false;
				}
				string text = string.Format("{0}/{1}", ServiceHealthDashboardUrl, "GetEventsForServiceInfrastructure");
				string text2 = CreateWebRequestData(serviceName, farmId);
				ULS.SendTraceTag(6121025u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.IsSPOIncidentActive: Calling SPOIncidentsDetectionJob.GetServiceHealthDashboardResponse with inputs: requestUri={0}, requestData={1}, farmId={2}, certificateThumbprint={3}", text, text2, farmId, certificateThumbprint);
				Dictionary<string, string[]> serviceHealthDashboardResponse = GetServiceHealthDashboardResponse(text, text2, farmId, x509Certificate);
				if (serviceHealthDashboardResponse == null)
				{
					ULS.SendTraceTag(6121026u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.IsSPOIncidentActive: Response from SPOIncidentsDetectionJob.GetServiceHealthDashboardResponse was null. Returning false.");
					return false;
				}
				ULS.SendTraceTag(6121027u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.IsSPOIncidentActive: Response dictionary from SPOIncidentsDetectionJob.GetServiceHealthDashboardResponse: {0}", string.Join("; ", serviceHealthDashboardResponse.Select((KeyValuePair<string, string[]> x) => x.Key + "=" + string.Join(",", x.Value))));
				string key = farmId.ToString("G");
				result = serviceHealthDashboardResponse.ContainsKey(key) && serviceHealthDashboardResponse[key].Length > 0;
			}
			else
			{
				result = !currentIncidentStatus;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5894484u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "SPOIncidentsDetectionJob.IsSPOIncidentActive: " + ex.ToString());
		}
		return result;
	}

	internal static void UpdateErrorTextsIfNeeded(ref string errorText, ref string linkText, ref string linkUrl, ref bool shouldIgnoreLinkValidation)
	{
		string text = errorText;
		string text2 = linkText;
		string text3 = linkUrl;
		bool flag = shouldIgnoreLinkValidation;
		try
		{
			ULS.SendTraceTag(5894485u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: About to call GetSPOIncidentBitStatus");
			bool sPOIncidentBitStatus = GetSPOIncidentBitStatus();
			ULS.SendTraceTag(5894486u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: GetSPOIncidentBitStatus returned {0}", sPOIncidentBitStatus);
			if (sPOIncidentBitStatus)
			{
				ULS.SendTraceTag(5628488u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: Received an active incident status");
				string empty = string.Empty;
				if (SPTenantAdmin.IsCurrentUserTenantAdministrator())
				{
					ULS.SendTraceTag(5894487u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: SPTenantAdmin.IsCurrentUserTenantAdministrator() returned true.");
					ULS.SendTraceTag(5903297u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: Because of a bug in SPTenantAdmin.IsCurrentUserTenantAdministrator(), we always display the IW Error message.");
					empty = SPResource.GetString("SPOIncidentIWErrorMessage");
				}
				else
				{
					ULS.SendTraceTag(5894488u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: SPTenantAdmin.IsCurrentUserTenantAdministrator() returned false.");
					empty = SPResource.GetString("SPOIncidentIWErrorMessage");
				}
				errorText = empty;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5894489u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: Some exception in this method.");
			ULS.SendTraceTag(5247373u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Monitorable, "SPOIncidentsDetectionJob.UpdateErrorTextsIfNeeded: " + ex.ToString());
			errorText = text;
			linkText = text2;
			linkUrl = text3;
			shouldIgnoreLinkValidation = flag;
		}
	}

	internal static bool GetSPOIncidentBitStatus()
	{
		SPOIncidentsDetectionJob sPOIncidentsDetectionJob = null;
		ULS.SendTraceTag(5894490u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: Just entered this method.");
		try
		{
			sPOIncidentsDetectionJob = SPFarm.Local.TimerService.JobDefinitions.GetValue<SPOIncidentsDetectionJob>("job-spo-incident-detection");
			ULS.SendTraceTag(5894491u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: spoIncidentJob is non null.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5247374u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Monitorable, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: Attempt to get instance of SPOIncidentsDetectionJob job failed with the error: {0}", ex.ToString());
		}
		bool flag = false;
		if (null == sPOIncidentsDetectionJob)
		{
			ULS.SendTraceTag(5247375u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.High, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: spoIncidentJob was null. Accessing the cached bit of the SPOIncidentsDetectionJob");
			flag = fActiveSPOIncidentCached.HasValue && fActiveSPOIncidentCached.Value;
			ULS.SendTraceTag(5894492u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: value of SPOIncidentsDetectionJob.fActiveSPOIncidentCached.HasValue={0}, SPOIncidentsDetectionJob.fActiveSPOIncidentCached.Value={1}, is_incident_active={2}.", fActiveSPOIncidentCached.HasValue, fActiveSPOIncidentCached.Value, flag);
		}
		else
		{
			flag = !sPOIncidentsDetectionJob.IsDisabled && sPOIncidentsDetectionJob.fActiveSPOIncident;
			ULS.SendTraceTag(5894493u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: value of spoIncidentJob.IsDisabled={0}, spoIncidentJob.fActiveSPOIncident={1}, is_incident_active={2}.", sPOIncidentsDetectionJob.IsDisabled, sPOIncidentsDetectionJob.fActiveSPOIncident, flag);
		}
		ULS.SendTraceTag(5894494u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Medium, "SPOIncidentsDetectionJob.GetSPOIncidentBitStatus: Returning is_incident_active = {0}.", flag);
		return flag;
	}

	private static string CreateWebRequestData(string servicename, int farmId)
	{
		string format = "{{\"serviceName\":\"{0}\",\"infrastructureUnitNames\":[\"{1}\"]}}";
		return string.Format(format, servicename, farmId);
	}

	private static Dictionary<string, string[]> GetServiceHealthDashboardResponse(string requestUri, string requestData, int farmId, X509Certificate certificate)
	{
		ServicePointManager.ServerCertificateValidationCallback = (object a, X509Certificate b, X509Chain c, SslPolicyErrors d) => true;
		Dictionary<string, string[]> result = null;
		try
		{
			HttpWebRequest httpWebRequest = (HttpWebRequest)WebRequest.Create(requestUri);
			httpWebRequest.ClientCertificates.Add(certificate);
			httpWebRequest.Headers.Add("OnBehalfOf:SPOFarmId=" + farmId);
			byte[] bytes = Encoding.UTF8.GetBytes(requestData);
			httpWebRequest.Method = "POST";
			httpWebRequest.ContentType = "application/json";
			httpWebRequest.ContentLength = bytes.Length;
			Stream requestStream = httpWebRequest.GetRequestStream();
			requestStream.Write(bytes, 0, bytes.Length);
			requestStream.Close();
			using WebResponse webResponse = httpWebRequest.GetResponse();
			Stream responseStream = webResponse.GetResponseStream();
			Type typeFromHandle = typeof(Dictionary<string, string[]>);
			DataContractJsonSerializer dataContractJsonSerializer = new DataContractJsonSerializer(typeFromHandle);
			result = (Dictionary<string, string[]>)dataContractJsonSerializer.ReadObject(responseStream);
		}
		catch (Exception ex)
		{
			string text = $"The following error occured making request to {requestUri} with post data \"{requestData}\" \n{ex.ToString()}";
			ULS.SendTraceTag(5247376u, ULSCat.msoulscat_WSS_WOPI, ULSTraceLevel.Unexpected, "SPOIncidentsDetectionJob.GetServiceHealthDashboardResponse: " + text);
		}
		return result;
	}
}
