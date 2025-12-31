using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Parser;

namespace Microsoft.Office.Server.Search.Connector.BDC.CustomConnector;

internal class CustomConnectorUtility
{
	private static object syncRoot = 1;

	internal static string GetModelFileForScheme(string scheme)
	{
		foreach (SPServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			ULS.SendTraceTag(1684680757u, ULSCat.msoulscat_SEARCH_ConnectorFramework, ULSTraceLevel.Verbose, "Checking for model file path in " + searchServiceApplication.Name + " for scheme " + scheme);
			string connectorModelFilePath = CustomConnectorContentSource.GetConnectorModelFilePath(searchServiceApplication, scheme);
			if (!string.IsNullOrEmpty(connectorModelFilePath))
			{
				return connectorModelFilePath;
			}
		}
		return null;
	}

	internal static string GetLobSystemProperty(string modelFilePath, string propertyName)
	{
		ULS.SendTraceTag(1684680758u, ULSCat.msoulscat_SEARCH_ConnectorFramework, ULSTraceLevel.Verbose, "Checking for property " + propertyName + " in model file " + modelFilePath);
		IMetadataCatalog catalog = null;
		lock (syncRoot)
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				catalog = LoadCatalog(modelFilePath);
			});
		}
		if (catalog != null)
		{
			foreach (KeyValuePair<string, ILobSystem> lobSystem in catalog.GetLobSystems("*"))
			{
				INamedPropertyDictionary properties = lobSystem.Value.GetProperties();
				if (properties.ContainsKey(propertyName))
				{
					return properties[propertyName] as string;
				}
			}
			return null;
		}
		throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.ConnectorFramework_UnableToLoadModelFile, CultureInfo.InvariantCulture), new object[1] { modelFilePath }));
	}

	internal static IMetadataCatalog LoadCatalog(string filePath)
	{
		FileBackedMetadataCatalog fileBackedMetadataCatalog = new FileBackedMetadataCatalog();
		FileStream stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
		fileBackedMetadataCatalog.ImportPackage(stream, new ParseContext(), PackageContents.Model | PackageContents.LocalizedNames | PackageContents.Permissions | PackageContents.Properties);
		Util.OverrideThrottleRuleToMax(fileBackedMetadataCatalog);
		return fileBackedMetadataCatalog;
	}
}
