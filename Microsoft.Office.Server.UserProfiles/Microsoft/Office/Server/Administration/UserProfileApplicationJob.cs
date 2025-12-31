using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[Guid("46FA06F8-A1BD-4049-81C5-58A1B38E61B1")]
internal abstract class UserProfileApplicationJob : SPFirstAvailableServiceJobDefinition
{
	[Persisted]
	private Guid m_UserProfileApplicationId;

	[Persisted]
	private string m_Data;

	public abstract SPSchedule DefaultSchedule { get; }

	internal static SPService ParentService => Microsoft.Office.Server.Administration.UserProfileService.Service;

	internal static IEnumerable<Type> Types => Microsoft.Office.Server.UserProfiles.AssemblyHelper.GetDerivedTypes<Microsoft.Office.Server.Administration.UserProfileApplicationJob>();

	internal Guid UserProfileApplicationId
	{
		get
		{
			return m_UserProfileApplicationId;
		}
		private set
		{
			m_UserProfileApplicationId = value;
		}
	}

	protected string Data
	{
		get
		{
			return m_Data;
		}
		set
		{
			m_Data = value;
		}
	}

	protected Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = UserProfileService.Applications[UserProfileApplicationId];
			if (userProfileApplication != null)
			{
				return userProfileApplication;
			}
			throw new InvalidOperationException();
		}
	}

	private Microsoft.Office.Server.Administration.UserProfileService UserProfileService
	{
		get
		{
			if (base.Service is Microsoft.Office.Server.Administration.UserProfileService)
			{
				return base.Service as Microsoft.Office.Server.Administration.UserProfileService;
			}
			throw new InvalidOperationException();
		}
	}

	public sealed override string DisplayName => string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UserProfileJob_Title"), new object[2] { UserProfileApplication.Name, JobDisplayName });

	public abstract string JobDisplayName { get; }

	public sealed override string Description => JobDescription;

	public abstract string JobDescription { get; }

	public override bool EnableBackup => true;

	protected SPJobState JobState { get; private set; }

	protected bool IsProfileDatabaseOnline
	{
		get
		{
			try
			{
				if (UserProfileApplication == null)
				{
					ULS.SendTraceTag(6554271u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "IsProfileDatabaseOnline: No UserProfileApplication exists.");
					return false;
				}
				if (UserProfileApplication.ProfileDatabase == null)
				{
					ULS.SendTraceTag(6554272u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "IsProfileDatabaseOnline: No ProfileDatabase exists.");
					return false;
				}
				if (!UserProfileApplication.ProfileDatabase.IsAvailable)
				{
					ULS.SendTraceTag(6554273u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "IsProfileDatabaseOnline: Profile Database is not available.");
					return false;
				}
				if (UserProfileApplication.ProfileDatabase.IsReadOnly)
				{
					ULS.SendTraceTag(6554274u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "IsProfileDatabaseOnline: Profile Database is read-only.");
					return false;
				}
				ULS.SendTraceTag(6554275u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "IsProfileDatabaseOnline: Profile Database is online.");
				return true;
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsFatalException(ex))
				{
					throw;
				}
				ULS.SendTraceTag(6554304u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "IsProfileDatabaseOnline failed with exception: {0}.", ex);
				return false;
			}
		}
	}

	public UserProfileApplicationJob()
	{
	}

	internal UserProfileApplicationJob(Microsoft.Office.Server.Administration.UserProfileApplication application, string jobName)
		: base(GenerateJobName(application, jobName), ParentService)
	{
		if (null == application)
		{
			throw new ArgumentNullException("application");
		}
		UserProfileApplicationId = application.Id;
	}

	private static string GenerateJobName(Microsoft.Office.Server.Administration.UserProfileApplication application, string jobName)
	{
		if (null == application)
		{
			throw new ArgumentNullException("application");
		}
		if (jobName == null)
		{
			throw new ArgumentNullException("jobName");
		}
		return application.Name + "_" + jobName;
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.ChangePersistedObjectParentId(ParentService.Id);
		Update(ensure: true);
		info.CurrentProgress = 100;
		return true;
	}

	public abstract void Execute();

	public sealed override void Execute(SPJobState jobState)
	{
		if (jobState == null)
		{
			throw new ArgumentNullException("jobState");
		}
		JobState = jobState;
		if (UserProfileApplication.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(5821642u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "[{0}]: Profile Application [Id={1},Status={2}] is not online. Job run aborted.", base.Name, UserProfileApplication.Id, UserProfileApplication.Status);
			return;
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(UserProfileApplication);
		if (null == proxy)
		{
			ULS.SendTraceTag(5821643u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "[{0}]: No proxy was found for Profile Application [Id={1}]. Job run aborted.", base.Name, UserProfileApplication.Id);
		}
		else if (proxy.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(5821644u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "[{0}]: Proxy [Id={1},Status={2}] is not online. Job run aborted.", base.Name, proxy.Id, proxy.Status);
		}
		else
		{
			Execute();
		}
	}
}
