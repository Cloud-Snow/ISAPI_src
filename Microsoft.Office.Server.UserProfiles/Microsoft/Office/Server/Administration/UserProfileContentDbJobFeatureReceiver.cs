using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public abstract class UserProfileContentDbJobFeatureReceiver : SPFeatureReceiver
{
	internal abstract string JobName { get; }

	internal abstract Type JobType { get; }

	internal abstract Microsoft.Office.Server.Administration.UserProfileContentDbJobDefinition CreateJobInstance(string name, SPWebApplication webApp);

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		try
		{
			SPWebApplication sPWebApplication = null;
			if (properties != null && properties.Feature != null)
			{
				sPWebApplication = properties.Feature.Parent as SPWebApplication;
			}
			if (sPWebApplication != null)
			{
				if (sPWebApplication is SPAdministrationWebApplication)
				{
					ULS.SendTraceTag(7627043u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Not activating feature because this is an administration web application", JobName);
				}
				else
				{
					ULS.SendTraceTag(7627072u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Activating feature", JobName);
					RegisterTimerJob(sPWebApplication);
				}
			}
			else
			{
				ULS.SendTraceTag(7627073u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Not activating feature because cannot get web application from the argument", JobName);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7627074u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}: We got exception while activating feature: {1}", JobName, ex);
			throw;
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(7627075u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Deactivating feature", JobName);
		try
		{
			if (properties != null && properties.Feature != null)
			{
				SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
				if (sPWebApplication != null && !(sPWebApplication is SPAdministrationWebApplication))
				{
					UnRegisterTimerJob(sPWebApplication);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7627076u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "{0}: We got exception while deactivating feature: {1}", JobName, ex);
		}
	}

	private void RegisterTimerJob(SPWebApplication webApp)
	{
		foreach (SPJobDefinition jobDefinition in webApp.JobDefinitions)
		{
			if (jobDefinition.GetType() == JobType)
			{
				ULS.SendTraceTag(7627077u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Job definition already exists, so skipping registration", JobName);
				return;
			}
		}
		Microsoft.Office.Server.Administration.UserProfileContentDbJobDefinition userProfileContentDbJobDefinition = CreateJobInstance(JobName, webApp);
		userProfileContentDbJobDefinition.Schedule = userProfileContentDbJobDefinition.DefaultSchedule;
		userProfileContentDbJobDefinition.Update();
		ULS.SendTraceTag(7627078u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Job registered", JobName);
	}

	private void UnRegisterTimerJob(SPWebApplication webApp)
	{
		int num = 0;
		foreach (SPJobDefinition jobDefinition in webApp.JobDefinitions)
		{
			if (jobDefinition.GetType() == JobType)
			{
				jobDefinition.Delete();
				ULS.SendTraceTag(7627079u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Job definition unregistered", JobName);
				num = checked(num + 1);
			}
		}
		if (num == 0)
		{
			ULS.SendTraceTag(7627080u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "{0}: Job definition does not exist, cannot unregister", JobName);
		}
	}
}
