using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Infrastructure;

[Guid("1F4CF7D3-51DC-49CB-8A5B-E05C5EAF318A")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class SharedServiceAccessControlList
{
	internal const string ClassID = "1F4CF7D3-51DC-49CB-8A5B-E05C5EAF318A";

	internal const string SerializedValueName = "PersistedXml";

	private const string ColNameUserOrGroup = "IdentityName";

	private const string ColNameDisplayName = "DisplayName";

	private const string ColNameSID = "SID";

	private const string ColNameRights = "Rights";

	internal static SPAcl<SharedServiceRights> DeserializeAclFromStorage(string persistedAcl)
	{
		SPAcl<SharedServiceRights> sPAcl = new SPAcl<SharedServiceRights>();
		ULS.SendTraceTag(1869375081u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Verbose, "SharedServiceAccessControlList: Constructing WSS Acl from persisted text = {0}", persistedAcl);
		if (!string.IsNullOrEmpty(persistedAcl))
		{
			XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(persistedAcl));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			while (xmlTextReader.Read())
			{
				if (xmlTextReader.NodeType != XmlNodeType.Element || !(xmlTextReader.Name == "Ace"))
				{
					continue;
				}
				string attribute = xmlTextReader.GetAttribute("IdentityName");
				ulong grantRightsMask = Convert.ToUInt64(xmlTextReader.GetAttribute("Rights"), CultureInfo.InvariantCulture);
				string attribute2 = xmlTextReader.GetAttribute("DisplayName");
				string attribute3 = xmlTextReader.GetAttribute("SID");
				ULS.SendTraceTag(1869375082u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.Verbose, "SharedServiceAccessControlList: Constructing WSS ACE with Identity '{0}' and Rights '{1}'", attribute, grantRightsMask.ToString(CultureInfo.InvariantCulture));
				try
				{
					if (string.IsNullOrEmpty(attribute2) && string.IsNullOrEmpty(attribute3))
					{
						sPAcl.Add(attribute, (SharedServiceRights)grantRightsMask, SharedServiceRights.None);
						continue;
					}
					byte[] securityIdentifier = (string.IsNullOrEmpty(attribute3) ? null : Convert.FromBase64String(attribute3));
					sPAcl.Add(attribute, attribute2, securityIdentifier, (SharedServiceRights)grantRightsMask, SharedServiceRights.None);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1869375083u, ULSCat.msoulscat_OSRV_SharedServices, ULSTraceLevel.High, "SharedServiceAccessControlList: Silently ignored error creating SPAce: {0}", ex.ToString());
				}
			}
		}
		return sPAcl;
	}
}
