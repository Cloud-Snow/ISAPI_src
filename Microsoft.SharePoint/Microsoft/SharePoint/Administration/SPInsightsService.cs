using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[Guid("240499E7-76FE-49D8-9CE1-EAB2AE251151")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SPInsightsService : SPWindowsService
{
	public override string TypeName => SPResource.GetString("SPODLWindowsServiceTypeName");

	public override string Description => SPResource.GetString("SPODLWindowsServiceDescription");

	public override string DisplayName => SPResource.GetString("SPODLWindowsServiceDisplayName");

	public SPActionLink ManageLink => new SPActionLink("/_admin/RuntimeTelemetry.aspx");

	public override bool AutoProvision
	{
		set
		{
			ULS.SendTraceTag(16848326u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Medium, "Checking whether Hybrid Auth is set for SPInsights before provisioning");
			if (!AutoProvision && value)
			{
				string value2 = null;
				SPOdlConfiguration instance = SPOdlConfiguration.GetInstance();
				try
				{
					ULS.SendTraceTag(16848327u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Medium, "Trying to read UploaderXML from configDB");
					string uploaderXml = instance.UploaderXml;
					XmlDocument xmlDocument = new XmlDocument();
					if (!string.IsNullOrEmpty(uploaderXml))
					{
						ULS.SendTraceTag(16848328u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Verbose, "Loading UploaderXML obtained from configDB in memory");
						xmlDocument.LoadXml(uploaderXml);
						XmlNode documentElement = xmlDocument.DocumentElement;
						XmlNode xmlNode = documentElement.SelectSingleNode("DestinationSettings/Destination[@Name='SPUnifiedAuditEntryDestination']");
						XmlElement xmlElement = (XmlElement)xmlNode;
						ULS.SendTraceTag(16848329u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Verbose, "Trying to read Tenant ID from the UploaderXml");
						value2 = xmlElement.GetAttribute("TenantId");
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(16848330u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Unexpected, "UploaderXml (therefore the attribute TenantID) cannot be read from configDB for unknown reason. Stack Trace: {0}", ex.StackTrace);
					throw new SPException(SPResource.GetString("OdlExeConfigNotRead"));
				}
				if (string.IsNullOrEmpty(value2))
				{
					ULS.SendTraceTag(16848331u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Unexpected, "Hybrid Auth appears to not be set since TenantID in uploaderXML is null. Not provisioning the service.");
					throw new InvalidOperationException(SPResource.GetString("SPInsightsAuthNotSet"));
				}
			}
			ULS.SendTraceTag(16848332u, ULSCat.msoulscat_WSS_ODL, ULSTraceLevel.Medium, "Hybrid Auth appears to be set for SPInsights. Allowing the service to provision.");
			base.AutoProvision = value;
		}
	}

	public SPInsightsService()
	{
	}

	internal SPInsightsService(string name, SPFarm farm)
		: base(name, farm)
	{
		base.ProcessIdentity.CurrentIdentityType = IdentityType.LocalSystem;
	}
}
