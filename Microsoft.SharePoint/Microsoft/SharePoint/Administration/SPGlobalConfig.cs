using System;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Security.Permissions;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Use the new <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> and <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> classes instead, to define configuration settings. </summary>
[Obsolete("Most of the functionality in this class is available in SPFarm or SPWebService.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPGlobalConfig
{
	internal const string TAG_Exclusion = "exclusion";

	internal const string TAG_Exclusions = "exclusions";

	internal const string TAG_Filter = "filter";

	internal const string TAG_Inclusion = "inclusion";

	internal const string TAG_Inclusions = "inclusions";

	private static Guid s_ClusterGuid = new Guid(347081780, 16137, 17439, 175, 93, 107, 190, 58, 181, 230, 48);

	private SPPropertyBag m_Properties;

	private SPWebServerCollection m_WebServers;

	private SPGlobalAdmin m_GlobalAdmin;

	/// <summary>Obsolete. Gets the GUID for the server farm. </summary>
	/// <returns>A System.Guid that specifies the server farm.</returns>
	public static Guid ClusterGuid => s_ClusterGuid;

	/// <summary>Obsolete. Gets a global administration object that provides access to administrative settings in the Windows SharePoint Services deployment.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPGlobalAdmin" /> object that represents the administrative settings.</returns>
	public SPGlobalAdmin GlobalAdmin => m_GlobalAdmin;

	/// <summary>Obsolete. Gets or sets the name of a SharePoint administrator group account. </summary>
	/// <returns>A string that contains a Microsoft Windows NT security group account name in the form Domain \ Name.</returns>
	public string AdminGroup
	{
		get
		{
			return string.Empty;
		}
		set
		{
			SPFarm.Local.PerformCentralAdministratorsGroupOperation(SPFarm.AdminGroupOperation.UpdateUsers, new string[1] { value }, null, out var _);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether full-text search is enabled in the Windows SharePoint Services deployment.</summary>
	/// <returns>true if full-text search is enabled; otherwise, false.</returns>
	[Obsolete("FullTextSearchEnabled is no longer supported; Use the Status property of the WSS Search Service (SPSearchService) object instead.", false)]
	public bool FullTextSearchEnabled
	{
		get
		{
			SPService value = SPFarm.Local.Services.GetValue<SPSearchService>("SPSearch4");
			if (value == null)
			{
				return false;
			}
			return value.Status == SPObjectStatus.Online;
		}
		set
		{
		}
	}

	/// <summary>Gets a Boolean value that specifies whether full-text search is supported in the Windows SharePoint Services deployment.</summary>
	/// <returns>true if full-text search is enabled; otherwise, false.</returns>
	[Obsolete("FullTextSearchSupported is no longer supported; It always returns true.", false)]
	public bool FullTextSearchSupported => true;

	/// <summary>Obsolete. Gets global configuration settings that are used in the Windows SharePoint Services deployment.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPPropertyBag" /> object that contains the global configuration settings. </returns>
	public SPPropertyBag Properties
	{
		get
		{
			if (m_Properties == null)
			{
				m_Properties = new SPClusterPropertyBagger(SPAdministrationWebApplication.Local).PropertyBag;
			}
			return m_Properties;
		}
	}

	/// <summary>Obsolete. Gets or sets file types that cannot be used in the Windows SharePoint Services deployment.</summary>
	/// <returns>A string collection of file name extensions (without periods) that specifies file types that cannot be used.</returns>
	public StringCollection BlockedFileTypes
	{
		get
		{
			StringCollection stringCollection = new StringCollection();
			foreach (string blockedFileExtension in SPAdministrationWebApplication.Local.BlockedFileExtensions)
			{
				stringCollection.Add(blockedFileExtension);
			}
			return stringCollection;
		}
		set
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			Collection<string> blockedFileExtensions = local.BlockedFileExtensions;
			blockedFileExtensions.Clear();
			StringEnumerator enumerator = value.GetEnumerator();
			try
			{
				while (enumerator.MoveNext())
				{
					string current = enumerator.Current;
					blockedFileExtensions.Add(current);
				}
			}
			finally
			{
				if (enumerator is IDisposable disposable)
				{
					disposable.Dispose();
				}
			}
			local.Update();
		}
	}

	/// <summary>Obsolete. Gets a Web server collection that represents all the front-end Web servers in the Windows SharePoint Services deployment.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebServerCollection" /> object that represents the servers.</returns>
	public SPWebServerCollection WebServers
	{
		get
		{
			if (m_WebServers == null)
			{
				return m_WebServers = new SPWebServerCollection();
			}
			return m_WebServers;
		}
	}

	/// <summary>Obsolete. Gets a quota template collection that represents all the quota templates for the Windows SharePoint Services deployment.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplateCollection" /> object that represents the quota templates.</returns>
	public SPQuotaTemplateCollection QuotaTemplates => SPFarm.Local.Services.GetValue<SPWebService>().QuotaTemplates;

	internal SPGlobalConfig()
	{
	}

	internal SPGlobalConfig(SPGlobalAdmin globalAdmin)
	{
		m_GlobalAdmin = globalAdmin;
	}
}
