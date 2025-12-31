using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteDirectory;

/// <summary>Represents a broken links checker job.</summary>
[Guid("BB3F67EA-77DD-4e3f-935B-6E553D5EC5B7")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class LinksCheckerJob : SPJobDefinition
{
	/// <summary>Represents the broken link checker name.</summary>
	public const string JobName = "SPS-SiteDirectoryLinksChecker";

	[Persisted]
	private string _SiteDirectoryConfig;

	[Persisted]
	private bool _IsMetaDataSyncEnabled;

	public override string DisplayName => StringResourceManager.GetString(LocStringId.LinksCheckerJob_Title);

	/// <summary>Gets or sets the site directory configuration.</summary>
	public string SiteDirectoryConfig
	{
		get
		{
			return _SiteDirectoryConfig;
		}
		set
		{
			_SiteDirectoryConfig = value;
		}
	}

	/// <summary>Gets or sets metadata sync.</summary>
	public bool IsMetaDataSyncEnabled
	{
		get
		{
			return _IsMetaDataSyncEnabled;
		}
		set
		{
			_IsMetaDataSyncEnabled = value;
		}
	}

	/// <summary>Creates a new instance of the broken links checker job.</summary>
	public LinksCheckerJob()
	{
	}

	internal LinksCheckerJob(SPService service)
		: base("SPS-SiteDirectoryLinksChecker", service, null, SPJobLockType.Job)
	{
	}

	/// <summary>Executes the broken link checker job.</summary>
	/// <param name="targetInstanceId"></param>
	public override void Execute(Guid targetInstanceId)
	{
		ULS.SendTraceTag(926507629u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "Begin LinksCheckerJob.Execute");
		try
		{
			if (SiteDirectoryConfig == null || string.IsNullOrEmpty(SiteDirectoryConfig.Trim()))
			{
				ULS.SendTraceTag(926507630u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.Verbose, "SiteDirectoryConfig was empty or null");
				return;
			}
			string[] viewUrls = GetViewUrls();
			if (viewUrls.Length == 0)
			{
				throw new LinksCheckerException(string.Format(CultureInfo.InvariantCulture, "SiteDirectoryConfig '{0}' has an incorrect format", new object[1] { SiteDirectoryConfig }));
			}
			string[] array = viewUrls;
			foreach (string text in array)
			{
				if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text.Trim()))
				{
					ULS.SendTraceTag(926507631u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "Checking broken links for '{0}'", text);
					CheckBrokenLinks(text);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(926507632u, ULSCat.msoulscat_SPS_SiteDirectory, ex, "An exception occurred in LinksCheckerJob.Execute");
			ULSEvent.eventSpsSiteDirectoryScanJob_Failure.Send(ex.ToString());
			throw;
		}
		finally
		{
			ULS.SendTraceTag(926507634u, ULSCat.msoulscat_SPS_SiteDirectory, ULSTraceLevel.High, "End LinksCheckerJob.Execute");
		}
	}

	/// <summary>Returns the urls.</summary>
	public string[] GetViewUrls()
	{
		return SiteDirectoryConfig.Split(',');
	}

	/// <summary>Sets the URLs.</summary>
	/// <param name="viewUrls"></param>
	public void SetViewUrls(string[] viewUrls)
	{
		string text = string.Empty;
		if (viewUrls != null)
		{
			foreach (string text2 in viewUrls)
			{
				text = ((!string.IsNullOrEmpty(text.Trim())) ? (text + "," + text2) : text2);
			}
		}
		SiteDirectoryConfig = text;
	}

	internal void SetDefaults()
	{
		base.Schedule = SPSchedule.FromString("daily at 01:00:00");
		SiteDirectoryConfig = null;
		IsMetaDataSyncEnabled = false;
	}

	private void CheckBrokenLinks(string viewUrl)
	{
		SPWeb currentWeb = null;
		SPList list = null;
		SPView viewHierarchy = SiteDirectoryUtil.GetViewHierarchy(viewUrl, out currentWeb, out list);
		try
		{
			int num = 0;
			SPQuery sPQuery = new SPQuery(viewHierarchy);
			sPQuery.ViewFields = "<FieldRef Name='URL'/><FieldRef Name='URLStatus'/>";
			do
			{
				SPListItemCollection items = list.GetItems(sPQuery);
				foreach (SPListItem item in items)
				{
					LinksCheckerProtocol.CheckAndUpdateLinkStatus(item, IsMetaDataSyncEnabled);
					num = checked(num + 1);
				}
				sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
			}
			while (sPQuery.ListItemCollectionPosition != null);
		}
		finally
		{
			if (currentWeb != null)
			{
				currentWeb.Site?.Close();
				currentWeb.Close();
			}
		}
	}
}
