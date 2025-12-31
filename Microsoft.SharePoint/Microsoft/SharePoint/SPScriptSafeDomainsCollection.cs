using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[Guid("49A32BD4-891E-42C3-9BE4-A1751AFCCC1C")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPScriptSafeDomainsCollection : SPScriptSafeCollection
{
	internal SPScriptSafeDomainsCollection(SPSite site)
		: base(site, ScriptSafeRecordTypes.ExternalDomain)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Add(string domain)
	{
		InternalAdd(domain);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Remove(string domain)
	{
		InternalRemove(domain);
	}

	protected internal override string ValidateAndNormalizeValue(string item)
	{
		ULS.SendTraceTag(70923u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Validating domain {0} as a valid domain", item);
		int num = item.IndexOf("://", StringComparison.OrdinalIgnoreCase);
		if (num != -1)
		{
			item = item.Substring(num + 3);
		}
		item = item.TrimEnd('/').ToLower(CultureInfo.CurrentCulture);
		if (item.Length == 0)
		{
			ULS.SendTraceTag(70924u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Domain validation for {0} failed. Value is emtpy.", item);
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "ScriptSafe_InvalidDomain"), "item");
		}
		try
		{
			SPUtility.ValidateHostName(item);
			return item;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(131362u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Domain validation for {0} failed. Details {1}", item, ex.ToString());
			throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentCulture, "ScriptSafe_InvalidDomain"), "item", ex);
		}
	}
}
