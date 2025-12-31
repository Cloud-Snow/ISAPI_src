using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Packaging;
using System.Resources;
using System.Text.RegularExpressions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Packaging;

internal class SPAppResources
{
	private PackagePart parentPart;

	private bool isInitialized;

	private PackagePart defaultResourcesPackagePart;

	private Dictionary<int, PackagePart> resourcesFiles;

	private List<AppResourceEntry> appResourceEntries;

	internal PackagePart DefaultResources
	{
		get
		{
			if (!isInitialized)
			{
				Initialize();
			}
			return defaultResourcesPackagePart;
		}
	}

	internal bool DefaultResourcesExists
	{
		get
		{
			if (!isInitialized)
			{
				Initialize();
			}
			return defaultResourcesPackagePart != null;
		}
	}

	internal Dictionary<int, PackagePart> ResourcesFiles
	{
		get
		{
			if (!isInitialized)
			{
				Initialize();
			}
			return resourcesFiles;
		}
	}

	internal bool ResourcesFilesExist
	{
		get
		{
			if (!isInitialized)
			{
				Initialize();
			}
			return resourcesFiles != null;
		}
	}

	internal IEnumerable<AppResourceEntry> AppResourceEntries
	{
		get
		{
			if (!isInitialized)
			{
				Initialize();
			}
			if (appResourceEntries == null)
			{
				LoadAppResourceEntries();
			}
			return appResourceEntries;
		}
	}

	internal SPAppResources(PackagePart parentPart)
	{
		this.parentPart = parentPart;
	}

	internal void Initialize()
	{
		ParseResources();
		isInitialized = true;
	}

	private void LoadAppResourceEntries()
	{
		appResourceEntries = new List<AppResourceEntry>();
		if (defaultResourcesPackagePart != null)
		{
			appResourceEntries.AddRange(GetResourceEntriesFromPackagePart(0, defaultResourcesPackagePart));
		}
		if (resourcesFiles == null)
		{
			return;
		}
		foreach (KeyValuePair<int, PackagePart> resourcesFile in resourcesFiles)
		{
			appResourceEntries.AddRange(GetResourceEntriesFromPackagePart(resourcesFile.Key, resourcesFile.Value));
		}
	}

	private static IEnumerable<AppResourceEntry> GetResourceEntriesFromPackagePart(int LCID, PackagePart resourceFilePackagePart)
	{
		List<AppResourceEntry> list = new List<AppResourceEntry>();
		using ResXResourceReader resXResourceReader = new ResXResourceReader(resourceFilePackagePart.GetStream());
		foreach (DictionaryEntry item2 in resXResourceReader)
		{
			AppResourceEntry item = new AppResourceEntry(LCID, item2.Key.ToString(), item2.Value.ToString());
			list.Add(item);
		}
		return list;
	}

	private void ParseResources()
	{
		ParseDefaultResource();
		ParseLanguageSpecificResources();
	}

	private void ParseLanguageSpecificResources()
	{
		using (new SPMonitoredScope("SPAppResources: ParseLanguageSpecificResources"))
		{
			IList<PackagePart> multipleTargetPartsOfRelationship = SPPackageUtility.GetMultipleTargetPartsOfRelationship(parentPart, "http://schemas.microsoft.com/sharepoint/2012/app/relationships/content-resource");
			if (multipleTargetPartsOfRelationship == null)
			{
				ULS.SendTraceTag(1410647u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "SPAppResources: ParseResources: no resource file relationships were found.");
				return;
			}
			resourcesFiles = new Dictionary<int, PackagePart>(multipleTargetPartsOfRelationship.Count);
			foreach (PackagePart item in multipleTargetPartsOfRelationship)
			{
				string originalString = item.Uri.OriginalString;
				string fileName = Path.GetFileName(originalString);
				Regex regex = new Regex("^[R|r]esources\\.([a-zA-Z0-9\\-]{2,32})\\.resx$", RegexOptions.None);
				Match match = regex.Match(fileName);
				if (match.Success)
				{
					string value = match.Groups[1].Value;
					CultureInfo cultureInfo;
					try
					{
						cultureInfo = new CultureInfo(value);
					}
					catch (CultureNotFoundException ex)
					{
						ULS.SendTraceTag(1410652u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Unexpected, "SPAppResources: CultureNotFoundException caught when trying to parse '{0}'. {1}", value, ex.ToString());
						throw new AppPackageValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "BadLanguageCultureId", value), ex);
					}
					try
					{
						resourcesFiles.Add(cultureInfo.LCID, item);
					}
					catch (ArgumentException ex2)
					{
						ULS.SendTraceTag(1410654u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Unexpected, "SPAppResources: ArgumentException caught when trying to add LCID '{0}' resource file '{1}' to the resouceFiles dictionary. {2}", cultureInfo.LCID, originalString, ex2);
						throw new AppPackageValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "DuplicateLanguageCultureId", value), ex2);
					}
					continue;
				}
				ULS.SendTraceTag(1410655u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.High, "SPAppResources: Failed to parse the language-culture from resource file name '{0}'.", originalString);
				throw new AppPackageValidationException(SPResource.GetString(CultureInfo.CurrentUICulture, "UnableToParseLanguageCultureId", originalString));
			}
		}
	}

	private void ParseDefaultResource()
	{
		using (new SPMonitoredScope("SPAppResources: ParseDefaultResource"))
		{
			PackagePart targetPartOfRelationship = SPPackageUtility.GetTargetPartOfRelationship(parentPart, "http://schemas.microsoft.com/sharepoint/2012/app/relationships/content-defaultresource", throwIfNotExists: false);
			if (targetPartOfRelationship != null)
			{
				defaultResourcesPackagePart = targetPartOfRelationship;
				return;
			}
			ULS.SendTraceTag(1410656u, ULSCat.msoulscat_WSS_AppDeployment, ULSTraceLevel.Medium, "SPAppResources: ParseResources: No default resource file was found.");
			defaultResourcesPackagePart = null;
		}
	}
}
