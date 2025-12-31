using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using Microsoft.SharePoint.Packaging;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;

internal class SPAppPackageHelper : ISPAppPackageHelper
{
	private int compatibilityLevel;

	private Guid productID;

	private bool isOfficeExtensionApp;

	private Version version;

	private string title;

	private string titleToken;

	private string prerequisites;

	private string appPermissionRequests;

	private SPAppTitleInfo titleInfo;

	private ReadOnlyCollection<int> supportedLocaleIds;

	private List<uint> globalLanguages;

	public SPAppSubtype AppSubtype
	{
		get
		{
			if (IsOfficeExtensionApp)
			{
				return SPAppSubtype.Content;
			}
			return SPAppSubtype.SPApp;
		}
	}

	public Guid ProductID => productID;

	public bool IsOfficeExtensionApp => isOfficeExtensionApp;

	public Version Version => version;

	public string Title => title;

	public string Prerequisites => prerequisites;

	public string AppPermissionRequests => appPermissionRequests;

	public bool IsAutohostedApp { get; private set; }

	public SPAppTitleInfo TitleInfo => titleInfo;

	public ReadOnlyCollection<int> SupportedLocaleIds => supportedLocaleIds;

	public List<uint> GlobalLanguages
	{
		get
		{
			if (globalLanguages == null)
			{
				globalLanguages = new List<uint>();
				foreach (SPLanguage globalLanguage in SPLanguageSettings.GetGlobalLanguages(compatibilityLevel))
				{
					globalLanguages.Add((uint)globalLanguage.LCID);
				}
			}
			return globalLanguages;
		}
	}

	internal SPAppPackageHelper(int compatibilityLevel)
	{
		this.compatibilityLevel = compatibilityLevel;
	}

	public void LoadPackage(Stream packageStream)
	{
		using SPAppPackage sPAppPackage = (SPAppPackage)SPPackageFactory.CreatePackage(packageStream);
		productID = sPAppPackage.AppManifest.ProductID;
		isOfficeExtensionApp = sPAppPackage.ContainsOfficeExtension;
		version = sPAppPackage.AppManifest.Version;
		titleToken = sPAppPackage.AppManifest.TitleToken;
		if (string.IsNullOrWhiteSpace(titleToken))
		{
			title = sPAppPackage.AppManifest.Title;
		}
		else
		{
			title = sPAppPackage.AppManifest.FindResourceEntry(titleToken, 0);
		}
		titleInfo = new SPAppTitleInfo(title);
		supportedLocaleIds = sPAppPackage.AppManifest.SupportedLanguages ?? new ReadOnlyCollection<int>(new List<int>());
		foreach (int supportedLocaleId in supportedLocaleIds)
		{
			uint bestMatchedLcid = 0u;
			if (SPLanguageSettings.TryDetermineLanguage(GlobalLanguages.ToArray(), new uint[1] { (uint)supportedLocaleId }, LanguageDecisionOptions.NoFuzzyMatching, out bestMatchedLcid) && !titleInfo.Languages.Contains((int)bestMatchedLcid))
			{
				string text = sPAppPackage.AppManifest.FindResourceEntry(titleToken, (int)bestMatchedLcid);
				titleInfo.SetTitle((int)bestMatchedLcid, text);
			}
		}
		if (sPAppPackage.AppManifest.AppPrerequisites != null)
		{
			prerequisites = sPAppPackage.AppManifest.AppPrerequisites.ToString();
		}
		if (sPAppPackage.AppManifest.AppPermissionRequests != null)
		{
			appPermissionRequests = sPAppPackage.AppManifest.AppPermissionRequests.ToString();
		}
		if (sPAppPackage.AppManifest.AppPrincipal != null)
		{
			appPermissionRequests += sPAppPackage.AppManifest.AppPrincipal.ToString();
		}
		if (sPAppPackage.ContainsAppPart("http://schemas.microsoft.com/sharepoint/2012/app/relationships/manifest-dacpac".ToString()) || sPAppPackage.ContainsAppPart("http://schemas.microsoft.com/sharepoint/2012/app/relationships/manifest-webdeploy".ToString()))
		{
			IsAutohostedApp = true;
		}
	}
}
