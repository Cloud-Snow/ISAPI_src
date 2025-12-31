using System;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides an abstraction for operations that require administrator access to the content space of a site collection.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSiteAdministration : IDisposable
{
	private SPSite m_Site;

	/// <summary>Gets or sets a value containing the user name of the site owner.</summary>
	/// <returns>A string containing the Login name of the site collection owner. This string cannot be empty. </returns>
	public string OwnerLoginName
	{
		get
		{
			return m_Site.Owner.LoginName;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new SPException(SPResource.GetString("OwnerNotSpecified"));
			}
			string text = string.Empty;
			try
			{
				text = m_Site.Owner.LoginName;
			}
			catch (SPException)
			{
			}
			m_Site.Owner = m_Site.RootWeb.EnsureUser(value);
			if (!m_Site.Owner.LoginName.Equals(text))
			{
				string name = WindowsIdentity.GetCurrent().Name;
				ULSEvent.eventULS6606.Send(name, SPResource.GetString("SiteOwnerReleasedEvent", text, Url));
				ULSEvent.eventULS6607.Send(name, SPResource.GetString("SiteOwnerGrantedEvent", m_Site.Owner.LoginName, Url));
			}
		}
	}

	/// <summary>Gets the e-mail address of the site owner.</summary>
	/// <returns>A string containing the e-mail address.</returns>
	public string OwnerEmail => m_Site.Owner.Email;

	public string OwnerDisplayName => m_Site.Owner.Name;

	/// <summary>Gets or sets the value indicating the Login name of the secondary owner of the site collection.</summary>
	/// <returns>A string containing the Login name. </returns>
	public string SecondaryContactLoginName
	{
		get
		{
			string result = string.Empty;
			if (m_Site.SecondaryContact != null)
			{
				result = m_Site.SecondaryContact.LoginName;
			}
			return result;
		}
		set
		{
			string text = string.Empty;
			try
			{
				if (m_Site.SecondaryContact != null)
				{
					text = m_Site.SecondaryContact.LoginName;
				}
			}
			catch (SPException)
			{
			}
			if (value != null && value.Trim().Length != 0)
			{
				m_Site.SecondaryContact = m_Site.RootWeb.EnsureUser(value);
			}
			else
			{
				m_Site.SecondaryContact = null;
			}
			string name = WindowsIdentity.GetCurrent().Name;
			if (text.Length > 0 && (m_Site.SecondaryContact == null || !m_Site.SecondaryContact.LoginName.Equals(text)))
			{
				ULSEvent.eventULS6608.Send(name, SPResource.GetString("SiteSecondaryOwnerReleasedEvent", text, Url));
			}
			if (m_Site.SecondaryContact != null && !m_Site.SecondaryContact.LoginName.Equals(text))
			{
				ULSEvent.eventULS6609.Send(name, SPResource.GetString("SiteSecondaryOwnerGrantedEvent", m_Site.SecondaryContact.LoginName, Url));
			}
		}
	}

	public string SecondaryContactEmail
	{
		get
		{
			if (m_Site.SecondaryContact != null)
			{
				return m_Site.SecondaryContact.Email;
			}
			return string.Empty;
		}
	}

	public string SecondaryContactDisplayName
	{
		get
		{
			if (m_Site.SecondaryContact != null)
			{
				return m_Site.SecondaryContact.Name;
			}
			return string.Empty;
		}
	}

	/// <summary>Gets the URL of the top-level site in this site collection. </summary>
	/// <returns>A string containing the URL. </returns>
	public string Url => m_Site.RootWeb.Url;

	/// <summary>Returns the title of the top-level site in this site collection. </summary>
	/// <returns>A string containing the title. </returns>
	public string Title => m_Site.RootWeb.Title;

	/// <summary>Gets the description of the top-level site in the collection. </summary>
	/// <returns>A string containing the description. </returns>
	public string Description => m_Site.RootWeb.Description;

	/// <summary>Gets a value indicating the amount of disk space used by the site collection. </summary>
	/// <returns>A 64-bit integer indicating the amount of space used by this site collection. </returns>
	public long DiskUsed => m_Site.Usage.Storage;

	public double CurrentResourceUsage => m_Site.CurrentResourceUsage;

	public double AverageResourceUsage => m_Site.AverageResourceUsage;

	/// <summary>Gets or sets a value indicating whether the site is blocked for read access. </summary>
	/// <returns>true if the site is blocked; otherwise, false.</returns>
	public bool ReadLocked
	{
		get
		{
			return m_Site.IsReadLocked;
		}
		set
		{
			m_Site.IsReadLocked = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether the site is blocked for write access.</summary>
	/// <returns>true if the site is blocked; otherwise, false.</returns>
	public bool WriteLocked
	{
		get
		{
			return m_Site.WriteLocked;
		}
		set
		{
			m_Site.WriteLocked = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the site is run in read-only mode.</summary>
	/// <returns>true if the site is run in read-only mode; otherwise, false.</returns>
	public bool ReadOnly
	{
		get
		{
			return m_Site.ReadOnly;
		}
		set
		{
			m_Site.ReadOnly = value;
		}
	}

	internal bool MaintenanceMode => m_Site.MaintenanceMode;

	internal bool Archived
	{
		get
		{
			return m_Site.Archived;
		}
		set
		{
			m_Site.Archived = value;
		}
	}

	internal bool ReadOnlyMode
	{
		get
		{
			return m_Site.ReadOnlyMode;
		}
		set
		{
			m_Site.ReadOnlyMode = value;
		}
	}

	/// <summary>Gets or sets a value indicating the reason for the lock, or additional lock information.</summary>
	/// <returns>A string containing lock information.</returns>
	public string LockIssue
	{
		get
		{
			return m_Site.LockIssue;
		}
		set
		{
			m_Site.LockIssue = value;
		}
	}

	/// <summary>Gets or sets the quota definition for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPQuota" /> object. </returns>
	public SPQuota Quota
	{
		get
		{
			return m_Site.Quota;
		}
		set
		{
			m_Site.Quota = value;
		}
	}

	public SPSiteSubscription SiteSubscription => m_Site.SiteSubscription;

	/// <summary>Get the number of users in this site collection.</summary>
	/// <returns>A 32-bit integer containing the number of users. </returns>
	public int UsersCount => m_Site.RootWeb.SiteUsers.Count;

	public SPAdministrationSiteType AdministrationSiteType
	{
		get
		{
			return m_Site.AdministrationSiteType;
		}
		set
		{
			m_Site.AdministrationSiteType = value;
		}
	}

	public bool AllowSelfServiceUpgrade
	{
		get
		{
			return m_Site.AllowSelfServiceUpgrade;
		}
		set
		{
			m_Site.AllowSelfServiceUpgrade = value;
		}
	}

	public bool InheritAllowSelfServiceUpgradeSetting
	{
		get
		{
			return m_Site.InheritAllowSelfServiceUpgradeSetting;
		}
		set
		{
			m_Site.InheritAllowSelfServiceUpgradeSetting = value;
		}
	}

	internal SPWeb RootWeb => m_Site.RootWeb;

	internal SPSite Site => m_Site;

	internal SPWebApplication WebApplication => m_Site.WebApplication;

	internal SPContentDatabase ContentDatabase => m_Site.ContentDatabase;

	internal Guid Id => m_Site.ID;

	internal bool Exists
	{
		get
		{
			try
			{
				_ = Url;
			}
			catch
			{
				return false;
			}
			return true;
		}
	}

	public bool RootWebProvisioned => m_Site.RootWeb.Provisioned;

	public string RootWebTemplate => m_Site.RootWeb.WebTemplate;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPSiteAdministration" /> class as specified by the URL. </summary>
	/// <param name="url">A string containing the URL of the top-level site in the site collection.           </param>
	public SPSiteAdministration(string url)
		: this(new SPSite(url))
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPSiteAdministration" /> class as specified by the site ID. </summary>
	/// <param name="siteId">A GUID that identifies the site collection.           </param>
	public SPSiteAdministration(Guid siteId)
		: this(new SPSite(siteId))
	{
	}

	internal SPSiteAdministration(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		m_Site = site;
		if (m_Site.WebApplication.Farm.CurrentUserIsAdministrator())
		{
			m_Site.AdministratorOperationMode = true;
		}
	}

	internal SPSiteAdministration(SPContentDatabase contentDatabase, string serverUri)
		: this(contentDatabase.Sites[serverUri])
	{
	}

	/// <summary>Adds a new site with the specified properties to the site collection.</summary>
	/// <param name="strWebUrl">A string containing the URL of the site.           </param>
	/// <param name="strTitle">A string containing the title of the site.            </param>
	/// <param name="strDescription">A string containing the description for the site.           </param>
	/// <param name="nLCID">A 32-bit integer containing the locale identifier for the site.           </param>
	/// <param name="strWebTemplate">A string containing the name of the Web template to apply to the new site.            </param>
	/// <param name="useUniquePermissions">true to use unique permission for the site; false to inherit permissions.           </param>
	/// <param name="bConvertIfThere">TODO       </param>
	public void AddWeb(string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool useUniquePermissions, bool bConvertIfThere)
	{
		m_Site.AllWebs.Add(strWebUrl, strTitle, strDescription, nLCID, strWebTemplate, useUniquePermissions, bConvertIfThere);
	}

	internal void AddWeb(string strFullWebUrl, string strWebUrl, string strTitle, string strDescription, uint nLCID, string strWebTemplate, bool useUniquePermissions, bool bConvertIfThere)
	{
		m_Site.AllWebs.Add(strFullWebUrl, strWebUrl, strTitle, strDescription, nLCID, strWebTemplate, useUniquePermissions, bConvertIfThere);
	}

	/// <summary>Applies a template to the top-level site in the collection. </summary>
	/// <param name="strWebTemplate">A string containing the name of the template.           </param>
	public void ApplyWebTemplate(string strWebTemplate)
	{
		m_Site.RootWeb.ApplyWebTemplate(strWebTemplate);
	}

	/// <summary>Deletes the site collection.</summary>
	public void Delete()
	{
		m_Site.Delete();
	}

	/// <summary>Deletes the site collection with the option of deleting the Active Directory accounts for this site collection. </summary>
	/// <param name="bDeleteADAccounts">true to delete the Active Directory accounts; otherwise, false.            </param>
	public void Delete(bool bDeleteADAccounts)
	{
		m_Site.Delete(bDeleteADAccounts);
	}

	public void Delete(bool deleteADAccounts, bool gradualDelete)
	{
		m_Site.Delete(deleteADAccounts, gradualDelete);
	}

	internal void Delete(bool deleteADAccounts, bool gradualDelete, bool deleteForMigration)
	{
		m_Site.Delete(deleteADAccounts, gradualDelete, deleteForMigration);
	}

	/// <summary>Immediately releases the unmanaged resources used by the <see cref="T:Microsoft.SharePoint.SPSite" /> object. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		if (m_Site != null)
		{
			m_Site.Dispose();
			m_Site = null;
		}
	}

	internal void RecycleBinDeleteAll()
	{
		m_Site.RecycleBin.DeleteAll();
	}

	public void CreatePreviewSPSite(bool upgrade, bool sendemail)
	{
		SPPreviewSitesManager.RequestNewPreviewSite(m_Site, upgrade, sendemail);
	}

	public void ClearMaintenanceMode()
	{
		if (m_Site.MaintenanceMode)
		{
			m_Site.MaintenanceMode = false;
		}
	}
}
