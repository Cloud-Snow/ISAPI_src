using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Threading;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("71A010A3-47E6-409e-8501-9E15CB874D44")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSearchService : SPWindowsService, IBackupRestore
{
	[Persisted]
	private string crawlAccount = string.Empty;

	[Persisted]
	private SPEncryptedString crawlPassword;

	[Persisted]
	private string contactEmail = string.Empty;

	[Persisted]
	private SearchPerformanceLevel perfLevel = SearchPerformanceLevel.PartlyReduced;

	[Persisted]
	private bool addStartAddressForNonNTZone;

	[Persisted]
	private int maxBackupDuration = 2880;

	private SecureString newCrawlPassword;

	private string m_BRName;

	public SearchPerformanceLevel PerformanceLevel
	{
		get
		{
			return perfLevel;
		}
		set
		{
			if (!Enum.IsDefined(typeof(SearchPerformanceLevel), value))
			{
				throw new InvalidEnumArgumentException("PerformanceLevel", (int)value, typeof(SearchPerformanceLevel));
			}
			perfLevel = value;
		}
	}

	public override string TypeName
	{
		get
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			if (local != null)
			{
				SPSearchServiceInstance sPSearchServiceInstance = null;
				foreach (SPContentDatabase contentDatabase in local.ContentDatabases)
				{
					sPSearchServiceInstance = contentDatabase.SearchServiceInstance as SPSearchServiceInstance;
				}
				if (sPSearchServiceInstance != null)
				{
					uint num = 0u;
					foreach (SPServiceInstance instance in base.Instances)
					{
						SPSearchServiceInstance sPSearchServiceInstance2 = instance as SPSearchServiceInstance;
						if (sPSearchServiceInstance2 != null)
						{
							num += sPSearchServiceInstance2.NonAdminStartAddressCount;
						}
					}
					if (num == 0)
					{
						return StringResourceManager.GetString(LocStringId.SPSearchService_DedicatedHelp_TypeName_Text);
					}
				}
			}
			return StringResourceManager.GetString(LocStringId.SPSearchService_TypeName_Text);
		}
	}

	public override bool Required => true;

	public override bool SystemService => false;

	public bool AddStartAddressForNonNTZone
	{
		get
		{
			return addStartAddressForNonNTZone;
		}
		set
		{
			addStartAddressForNonNTZone = value;
		}
	}

	public int MaxBackupDuration
	{
		get
		{
			return maxBackupDuration;
		}
		set
		{
			maxBackupDuration = value;
		}
	}

	internal string CrawlAccount
	{
		get
		{
			return crawlAccount;
		}
		set
		{
			if (value == null)
			{
				crawlAccount = string.Empty;
			}
			else
			{
				crawlAccount = value.Trim();
			}
		}
	}

	internal SecureString CrawlPassword
	{
		get
		{
			if (newCrawlPassword != null)
			{
				return newCrawlPassword;
			}
			if (!(crawlPassword == null))
			{
				return crawlPassword.SecureStringValue;
			}
			return null;
		}
		set
		{
			if (value == null)
			{
				newCrawlPassword = SearchAdminUtils.SecureStringFromString(string.Empty);
			}
			else
			{
				newCrawlPassword = value;
			}
			if (crawlPassword == null)
			{
				crawlPassword = new SPEncryptedString(null, this);
			}
		}
	}

	internal string ContactEmail
	{
		get
		{
			return contactEmail;
		}
		set
		{
			if (value == null || value.Trim().Length == 0)
			{
				throw new ArgumentNullException("ContactEmail");
			}
			contactEmail = value.Trim();
		}
	}

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired => 0uL;

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanRenameOnRestore => false;

	string IBackupRestore.Name
	{
		get
		{
			if (m_BRName == null)
			{
				m_BRName = TypeName;
			}
			return m_BRName;
		}
		set
		{
			m_BRName = value;
		}
	}

	public SPSearchService()
	{
	}

	public SPSearchService(string name, SPFarm farm)
		: base(name, farm)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (!name.Equals("SPSearch4", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentOutOfRangeException("name", name, string.Empty);
		}
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		ContactEmail = "someone@example.com";
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905440u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			PerformanceLevel = SearchPerformanceLevel.Reduced;
		}
	}

	public override void Provision()
	{
		base.Provision();
		if (string.IsNullOrEmpty(ContactEmail) || "someone@example.com".Equals(ContactEmail, StringComparison.InvariantCultureIgnoreCase))
		{
			SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
			if (null != local)
			{
				string outboundMailSenderAddress = local.OutboundMailSenderAddress;
				if (!string.IsNullOrEmpty(outboundMailSenderAddress) && !ContactEmail.Equals(outboundMailSenderAddress, StringComparison.OrdinalIgnoreCase))
				{
					ContactEmail = local.OutboundMailSenderAddress;
					ULS.SendTraceTag(1684761653u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPSearchService.Provision: Setting contact e-mail.");
					Update();
				}
			}
		}
		if (base.Status != SPObjectStatus.Online)
		{
			base.Status = SPObjectStatus.Online;
			Update();
		}
	}

	public override void Unprovision()
	{
		base.Unprovision();
		if (base.Status != SPObjectStatus.Disabled)
		{
			base.Status = SPObjectStatus.Disabled;
		}
		Update();
	}

	public override void Update()
	{
		if (newCrawlPassword != null)
		{
			crawlPassword.UpdateSecureStringValue(newCrawlPassword);
			newCrawlPassword = null;
		}
		base.Update();
	}

	public override void Delete()
	{
		Unprovision();
		base.Delete();
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		info.SetParameter("SPName", base.Name);
		return true;
	}

	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		info.CurrentProgress = 50;
		return true;
	}

	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		info.CurrentProgress = 100;
		return true;
	}

	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		List<IBackupRestore> list = new List<IBackupRestore>();
		foreach (SPServiceInstance instance in base.Instances)
		{
			if (instance.Status == SPObjectStatus.Online && instance is IBackupRestore item)
			{
				list.Add(item);
			}
		}
		if (list.Count == 0)
		{
			ULS.SendTraceTag(1684761654u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SPSearchService.AddBackupObjects: SPSearch service is not provisioned on the farm; dont't include SPSearch object in the backup tree.");
			return;
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", StringResourceManager.GetString(LocStringId.SPSearchService_BR_Type_Text));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", StringResourceManager.GetString(LocStringId.SPSearchService_BR_Description_Text));
		foreach (IBackupRestore item2 in list)
		{
			item2.AddBackupObjects(sPBackupRestoreObject);
		}
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		return true;
	}

	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		SPSearchJobDefinition searchJobDefinition = SPSearchJobDefinition.GetSearchJobDefinition(this);
		if (null != searchJobDefinition)
		{
			searchJobDefinition.IsDisabled = true;
			searchJobDefinition.Update();
			Thread.Sleep(TimeSpan.FromSeconds(90.0));
		}
		info.CurrentProgress = 50;
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 100;
		}
		SPSearchJobDefinition searchJobDefinition = SPSearchJobDefinition.GetSearchJobDefinition(this);
		if (null != searchJobDefinition)
		{
			searchJobDefinition.IsDisabled = false;
			searchJobDefinition.Update();
		}
		return true;
	}

	internal static SPSearchService GetService(SPFarm farm)
	{
		if (null == farm)
		{
			farm = SPFarm.Local;
			if (null == farm)
			{
				return null;
			}
		}
		return farm.Services.GetValue<SPSearchService>("SPSearch4");
	}

	internal SPSearchServiceInstance GetApplication(string application)
	{
		return GetApplication(application, throwIfError: true);
	}

	internal SPSearchServiceInstance GetApplication(string application, bool throwIfError)
	{
		if (base.Status != SPObjectStatus.Online)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Administration_ServiceIsOffline));
		}
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		foreach (SPServiceInstance instance in base.Instances)
		{
			SPSearchServiceInstance sPSearchServiceInstance = instance as SPSearchServiceInstance;
			if (sPSearchServiceInstance != null && application.Equals(sPSearchServiceInstance.ApplicationName, StringComparison.OrdinalIgnoreCase))
			{
				return sPSearchServiceInstance;
			}
		}
		if (throwIfError)
		{
			throw new ArgumentOutOfRangeException("application", application, string.Empty);
		}
		return null;
	}
}
