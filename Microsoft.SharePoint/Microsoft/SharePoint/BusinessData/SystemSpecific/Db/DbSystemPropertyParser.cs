using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.SystemSpecific.Db;

internal static class DbSystemPropertyParser
{
	internal static DbAuthenticationMode GetDbAuthenticationMode(INamedPropertyDictionary lobSystemInstanceProperties)
	{
		if (lobSystemInstanceProperties == null)
		{
			throw new ArgumentNullException("lobSystemInstanceProperties");
		}
		DbAuthenticationMode dbAuthenticationMode = DbAuthenticationMode.PassThrough;
		if (lobSystemInstanceProperties.ContainsKey("AuthenticationMode"))
		{
			string text = lobSystemInstanceProperties["AuthenticationMode"] as string;
			if (string.IsNullOrEmpty(text))
			{
				throw new InvalidMetadataPropertyException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DbSystemPropertyParser_cs0"), new object[2]
				{
					"AuthenticationMode",
					lobSystemInstanceProperties["AuthenticationMode"]
				}));
			}
			dbAuthenticationMode = (DbAuthenticationMode)Enum.Parse(typeof(DbAuthenticationMode), text.Trim());
		}
		if (PortalLog.ShouldLog(PortalLogLevel.Information, ULSCat.msoulscat_SPS_BusinessData))
		{
			PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Chose " + dbAuthenticationMode.ToString() + " auth mode");
		}
		return dbAuthenticationMode;
	}
}
