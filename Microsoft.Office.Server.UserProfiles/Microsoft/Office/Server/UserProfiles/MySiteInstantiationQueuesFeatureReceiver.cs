using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MySiteInstantiationQueuesFeatureReceiver : SPFeatureReceiver
{
	private const int DefaultNumberOfQueues = 2;

	private static Guid s_featureGuid = new Guid("65B53AAF-4754-46D7-BB5B-7ED4CF5564E1");

	public static Guid FeatureGuid => s_featureGuid;

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(2397459u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "About to run MySiteInstantiationQueuesFeatureReceiver::FeatureInstalled");
		try
		{
			if (properties == null || properties.Feature == null)
			{
				return;
			}
			SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
			if (sPWebApplication != null)
			{
				if (sPWebApplication is SPAdministrationWebApplication)
				{
					ULS.SendTraceTag(2397460u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Ommitting registration of MySiteInstantiationQueues timer jobs because this is an administration web application");
				}
				else
				{
					RegisterInstantiationQueuesTimerJobDefinitions(sPWebApplication);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2397461u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "MySiteInstantiationQueuesFeatureReceiver::FeatureInstalled failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(2397462u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "About to run MySiteInstantiationQueuesFeatureReceiver::FeatureUninstalling");
		try
		{
			if (properties != null && properties.Feature != null)
			{
				SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
				if (sPWebApplication != null && !(sPWebApplication is SPAdministrationWebApplication))
				{
					UnRegisterInstantiationQueuesTimerJobDefininitions(sPWebApplication);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2397463u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "MySiteInstantiationQueuesFeatureReceiver::FeatureUninstalling failed. Exception: {0}.", ex.ToString());
		}
	}

	public static void RegisterInstantiationQueuesTimerJobDefinitions(SPWebApplication webApp)
	{
		RegisterInteractiveJobDefinition(webApp);
		RegisterSecondInteractiveJobDefinitionAndConfigSetting(webApp);
		RegisterNonInteractiveJobDefinition(webApp);
	}

	private static void UnRegisterInstantiationQueuesTimerJobDefininitions(SPWebApplication webApp)
	{
		Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid().ToString());
		if (null != value)
		{
			value.Delete();
		}
		Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition value2 = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid().ToString());
		if (null != value2)
		{
			value2.Delete();
		}
		Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition value3 = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid().ToString());
		if (null != value3)
		{
			value3.Delete();
		}
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings child = webApp.GetChild<Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings>(Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings.MySiteInstantiationJobConfigSettingsName);
		if (child != null)
		{
			child.Delete();
		}
	}

	private static void RegisterNonInteractiveJobDefinition(SPWebApplication webApp)
	{
		SPSchedule schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
		Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.JobName);
		if (value == null)
		{
			value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid().ToString());
		}
		if (value == null)
		{
			using (Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition nonInteractiveMySiteInstantiationWorkItemJobDefinition = new Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition(Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.JobName, webApp))
			{
				nonInteractiveMySiteInstantiationWorkItemJobDefinition.Schedule = schedule;
				nonInteractiveMySiteInstantiationWorkItemJobDefinition.Update();
				ULS.SendTraceTag(2397464u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "RegisterNonInteractiveJobDefinition: Created non-interactive mySiteInstantiation job definition.");
				return;
			}
		}
		ULS.SendTraceTag(2397465u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "RegisterNonInteractiveJobDefinition: Skipped non-interactive mySiteInstantiation job definition since it already exists.");
	}

	private static void RegisterInteractiveJobDefinition(SPWebApplication webApp)
	{
		SPSchedule schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
		Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.JobName);
		if (value == null)
		{
			value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid().ToString());
		}
		if (value == null)
		{
			using (Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition interactiveMySiteInstantiationWorkItemJobDefinition = new Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition(Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.JobName, webApp))
			{
				interactiveMySiteInstantiationWorkItemJobDefinition.Schedule = schedule;
				interactiveMySiteInstantiationWorkItemJobDefinition.Update();
				ULS.SendTraceTag(2397466u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "RegisterInteractiveJobDefinition: Created interactive mySiteInstantiation job definition.");
				return;
			}
		}
		ULS.SendTraceTag(2397467u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "RegisterInteractiveJobDefinition: Skipped interactive mySiteInstantiation job definition since it already exists.");
	}

	internal static void RegisterSecondInteractiveJobDefinitionAndConfigSetting(SPWebApplication webApp)
	{
		SPSchedule schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
		Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.JobName);
		if (value == null)
		{
			value = webApp.JobDefinitions.GetValue<Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition>(Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid().ToString());
		}
		if (value == null)
		{
			using Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition secondInteractiveMySiteInstantiationWorkItemJobDefinition = new Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition(Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.JobName, webApp);
			secondInteractiveMySiteInstantiationWorkItemJobDefinition.Schedule = schedule;
			secondInteractiveMySiteInstantiationWorkItemJobDefinition.Update();
			ULS.SendTraceTag(2488475u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Register Second InteractiveJobDefinition: Created second interactive mySiteInstantiation job definition.");
		}
		else
		{
			ULS.SendTraceTag(2488476u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Register Second InteractiveJobDefinition: Skipped second interactive mySiteInstantiation job definition since it already exists.");
		}
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings child = webApp.GetChild<Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings>(Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings.MySiteInstantiationJobConfigSettingsName);
		if (child == null)
		{
			ULS.SendTraceTag(2488477u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Register Second InteractiveJobDefinition going to set the MySiteInstantiationJobConfigSettings to default of {0}.", 2);
			child = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings(webApp, Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings.MySiteInstantiationJobConfigSettingsGuid);
			child.NumberOfInstantiationQueues = 2;
			child.Update(ensure: true);
		}
	}
}
