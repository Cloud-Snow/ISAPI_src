using System;
using System.Globalization;
using System.IO;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.Office.Server.Search.Connector.BDC.CustomConnector;
using Microsoft.SharePoint;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Parser;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal class CustomConnectorSchemaCacheEntry
{
	private object syncRoot = 1;

	private DateTime lastAccessedTime;

	private IMetadataCatalog catalog;

	internal DateTime LastAccessedTime
	{
		get
		{
			lock (syncRoot)
			{
				return lastAccessedTime;
			}
		}
	}

	internal IMetadataCatalog Catalog
	{
		get
		{
			lock (syncRoot)
			{
				lastAccessedTime = DateTime.Now;
				return catalog;
			}
		}
	}

	internal CustomConnectorSchemaCacheEntry(string scheme)
	{
		lastAccessedTime = DateTime.Now;
		LoadCatalog(scheme);
	}

	private void LoadCatalog(string scheme)
	{
		lock (syncRoot)
		{
			string modelPath = CustomConnectorUtility.GetModelFileForScheme(scheme);
			if (string.IsNullOrEmpty(modelPath))
			{
				throw new InvalidOperationException(StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_ConnectionRegistrationError, CultureInfo.InvariantCulture));
			}
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				FileBackedMetadataCatalog fileBackedMetadataCatalog = new FileBackedMetadataCatalog();
				FileStream stream = File.Open(modelPath, FileMode.Open, FileAccess.Read, FileShare.Read);
				fileBackedMetadataCatalog.ImportPackage(stream, new ParseContext(), PackageContents.Model | PackageContents.LocalizedNames | PackageContents.Permissions | PackageContents.Properties);
				Util.OverrideThrottleRuleToMax(fileBackedMetadataCatalog);
				catalog = fileBackedMetadataCatalog;
			});
		}
	}
}
