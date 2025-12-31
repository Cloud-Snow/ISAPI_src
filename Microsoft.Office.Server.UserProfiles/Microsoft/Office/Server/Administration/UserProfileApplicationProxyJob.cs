using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.Server.Administration;

[Guid("D1FAAEDE-7787-4519-9404-A180A7E4AAA2")]
internal abstract class UserProfileApplicationProxyJob : SPFirstAvailableServiceJobDefinition
{
	[Persisted]
	private Guid m_UserProfileApplicationProxyId;

	[Persisted]
	private string m_Data;

	public abstract SPSchedule DefaultSchedule { get; }

	internal static SPService ParentService => SPFarm.Local.TimerService;

	internal static IEnumerable<Type> Types => Microsoft.Office.Server.UserProfiles.AssemblyHelper.GetDerivedTypes<Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob>();

	internal Guid UserProfileApplicationProxyId
	{
		get
		{
			return m_UserProfileApplicationProxyId;
		}
		private set
		{
			m_UserProfileApplicationProxyId = value;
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

	protected Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = UserProfileServiceProxy.ApplicationProxies[UserProfileApplicationProxyId];
			if (userProfileApplicationProxy != null)
			{
				return userProfileApplicationProxy;
			}
			throw new UserProfileApplicationNotAvailableException("UserProfileApplicationNotAvailableException_Logging :: UserProfileApplicationProxy.UserProfileApplicationProxy Proxy is null");
		}
	}

	private Microsoft.Office.Server.Administration.UserProfileServiceProxy UserProfileServiceProxy
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileServiceProxy value = base.Farm.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileServiceProxy>(string.Empty);
			if (value != null)
			{
				return value;
			}
			throw new InvalidOperationException();
		}
	}

	public sealed override string DisplayName => string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UserProfileJob_Title"), new object[2] { UserProfileApplicationProxy.Name, JobDisplayName });

	public abstract string JobDisplayName { get; }

	public sealed override string Description => JobDescription;

	public abstract string JobDescription { get; }

	public override bool EnableBackup => true;

	protected SPJobState JobState { get; private set; }

	public UserProfileApplicationProxyJob()
	{
	}

	internal UserProfileApplicationProxyJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy appProxy, string jobName)
		: base(GenerateJobName(appProxy, jobName), ParentService)
	{
		if (null == appProxy)
		{
			throw new ArgumentNullException("appProxy");
		}
		UserProfileApplicationProxyId = appProxy.Id;
	}

	private static string GenerateJobName(Microsoft.Office.Server.Administration.UserProfileApplicationProxy appProxy, string jobName)
	{
		if (null == appProxy)
		{
			throw new ArgumentNullException("appProxy");
		}
		if (jobName == null)
		{
			throw new ArgumentNullException("jobName");
		}
		return appProxy.Name + "_" + jobName;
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
		if (UserProfileApplicationProxy.Status == SPObjectStatus.Online)
		{
			Execute();
		}
	}
}
