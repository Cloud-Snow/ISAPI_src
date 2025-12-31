using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

internal sealed class SyndicationFeatureReceiver : SPFeatureReceiver
{
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
		if (!(sPWebApplication == null) && !(sPWebApplication is SPAdministrationWebApplication))
		{
			EnsureSubscriberTimerJob(sPWebApplication);
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
		if (!(sPWebApplication == null) && !(sPWebApplication is SPAdministrationWebApplication))
		{
			EnsureNoSubscriberTimerJob(sPWebApplication);
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	private static void EnsureSubscriberTimerJob(SPWebApplication webApplication)
	{
		SubscriberTimerJobDefinition value = webApplication.JobDefinitions.GetValue<SubscriberTimerJobDefinition>("MetadataSubscriberTimerJob");
		if (value == null)
		{
			value = new SubscriberTimerJobDefinition(webApplication);
			SPHourlySchedule sPHourlySchedule = new SPHourlySchedule();
			sPHourlySchedule.BeginMinute = 0;
			sPHourlySchedule.EndMinute = 59;
			value.Schedule = sPHourlySchedule;
			value.Update();
			ULS.SendTraceTag(963535160u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Metadata subscriber timer job is created and associated with the web application {0}.", webApplication.Name);
		}
	}

	private static void EnsureNoSubscriberTimerJob(SPWebApplication webApplication)
	{
		SubscriberTimerJobDefinition subscriberTimerJobDefinition = null;
		subscriberTimerJobDefinition = webApplication.JobDefinitions.GetValue<SubscriberTimerJobDefinition>("MetadataSubscriberTimerJob");
		if (subscriberTimerJobDefinition != null)
		{
			subscriberTimerJobDefinition.Delete();
			ULS.SendTraceTag(963535201u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Removed metadata subscriber timer job from the web application {0}.", webApplication.Name);
		}
	}
}
