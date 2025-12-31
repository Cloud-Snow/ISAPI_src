using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Publishing;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class PublishingTimerJobsFeatureHandler : SPFeatureReceiver
{
	private const string VariationsInfrastructure = "VariationsInfrastructure";

	private const string SitemapTimerJob = "SitemapTimerJob";

	private const string SearchChangeLogGeneratorTimerJob = "SearchChangeLogGeneratorJob";

	/// <param name="properties"></param>
	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		ULS.SendTraceTag(1651193449u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingTimerJobs Feature activation started.");
		try
		{
			CommonUtilities.ConfirmNotNull(properties, "properties");
			CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
			SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
			CommonUtilities.ConfirmNotNull(sPWebApplication, "webApplication");
			if (sPWebApplication is SPAdministrationWebApplication)
			{
				ULS.SendTraceTag(1651193450u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Omitting registration of Publishing timer jobs because this is an administration web application.");
			}
			else
			{
				AddSchedulingJobDefinitions(sPWebApplication);
				AddNotificationJobDefinition(sPWebApplication);
				AddSitemapJobDefinitions(sPWebApplication);
				AddPropagateItemsJobDefinition(sPWebApplication);
				AddSearchChangeLogGeneratorJobDefinition(sPWebApplication);
				AddVariationSpawningJobDefinitions(sPWebApplication, updateExisting: false);
				AddPersistedNavTermSetSyncJobDefinition(sPWebApplication);
			}
			ULS.SendTraceTag(1651193451u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PublishingTimerJobs Feature activation completed successfully.");
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1651193452u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "PublishingTimerJobs Feature activation failed. Exception: %s.", ex.ToString());
			throw;
		}
	}

	/// <param name="properties"></param>
	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
	}

	/// <param name="properties"></param>
	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	/// <param name="properties"></param>
	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		CommonUtilities.ConfirmNotNull(upgradeActionName, "upgradeActionName");
		CommonUtilities.ConfirmNotNull(properties, "properties");
		CommonUtilities.ConfirmNotNull(properties.Feature, "properties.Feature");
		CommonUtilities.ConfirmNotNull(properties.Feature.Parent, "properties.Feature.Parent");
		SPWebApplication sPWebApplication = properties.Feature.Parent as SPWebApplication;
		if (!(sPWebApplication == null))
		{
			SPLog instance = SPLog.GetInstance(typeof(PublishingFeatureHandler));
			switch (upgradeActionName)
			{
			case "VariationsInfrastructure":
				RemoveVariationJobs(sPWebApplication, instance);
				AddVariationSpawningJobDefinitions(sPWebApplication, updateExisting: true);
				break;
			case "SitemapTimerJob":
				AddSitemapJobDefinitions(sPWebApplication);
				break;
			case "PersistedNavTermSetSyncJob":
				AddPersistedNavTermSetSyncJobDefinition(sPWebApplication);
				break;
			case "SearchChangeLogGeneratorJob":
				RemoveSearchChangeLogGeneratorJobDefinition(sPWebApplication);
				AddSearchChangeLogGeneratorJobDefinition(sPWebApplication);
				break;
			}
		}
	}

	private static void AddPropagateItemsJobDefinition(SPWebApplication webApp)
	{
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				PropagateListItemJob value = webApp.JobDefinitions.GetValue<PropagateListItemJob>(PropagateListItemJob.DefaultTimerJobName);
				if (value == null)
				{
					SPMinuteSchedule schedule = new SPMinuteSchedule
					{
						BeginSecond = 0,
						EndSecond = 59,
						Interval = 15
					};
					PropagateListItemJob propagateListItemJob = new PropagateListItemJob(webApp);
					propagateListItemJob.Schedule = schedule;
					propagateListItemJob.Update();
					ULS.SendTraceTag(1406735u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Propagate items timer job created.");
				}
				else
				{
					ULS.SendTraceTag(1406736u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Skipped creating Propagate items timer job since it already exists.");
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1406737u, ULSCat.msoulscat_CMS_Provisioning, ex, "AddPropagateItemsJobDefinition failed.");
			throw ProvisioningHelper.HandleProvisioningError("Propagate items timer job creation failure", ex);
		}
	}

	private static void AddNotificationJobDefinition(SPWebApplication webApp)
	{
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				NotificationJobDefinition value = webApp.JobDefinitions.GetValue<NotificationJobDefinition>(NotificationJobDefinition.DefaultTimerJobName);
				if (value == null)
				{
					value = webApp.JobDefinitions.GetValue<NotificationJobDefinition>(NotificationJobDefinition.NotificationJobGuid.ToString());
				}
				if (value == null)
				{
					SPSchedule schedule = new SPDailySchedule();
					NotificationJobDefinition notificationJobDefinition = new NotificationJobDefinition(webApp);
					notificationJobDefinition.Schedule = schedule;
					notificationJobDefinition.Update();
					ULS.SendTraceTag(1651193453u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Notification timer job created.");
				}
				else
				{
					ULS.SendTraceTag(1651193454u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Skipped creating Notification timer job since it already exists.");
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1651193455u, ULSCat.msoulscat_CMS_Provisioning, ex, "AddNotificationJobDefinition failed.");
			throw ProvisioningHelper.HandleProvisioningError("Notification timer job creation failure", ex);
		}
	}

	private static void AddSitemapJobDefinitions(SPWebApplication webApp)
	{
		ULS.SendTraceTag(812258u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Creating sitemap timer job for Web Application:'{0}'.", webApp.DisplayName);
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPJobDefinition sPJobDefinition = webApp.JobDefinitions.GetValue<SPSitemapJobDefinition>("SPSitemapJobDefinition");
				if (sPJobDefinition == null)
				{
					sPJobDefinition = new SPSitemapJobDefinition(webApp)
					{
						Schedule = new SPDailySchedule
						{
							BeginHour = 2,
							EndHour = 23,
							EndMinute = 59
						}
					};
					ULS.SendTraceTag(812259u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Sitemap timer job created: '{0}'", webApp.Id);
				}
				else
				{
					ULS.SendTraceTag(812288u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Sitemap timer job existed: '{0}'", webApp.Id);
				}
				sPJobDefinition.IsDisabled = false;
				sPJobDefinition.Update();
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(812289u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Sitemap timer job creation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	private static void RemoveSearchChangeLogGeneratorJobDefinition(SPWebApplication webApp)
	{
		ULS.SendTraceTag(2478162u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Remove Search ChangeLog Generator job for Web Application:'{0}'.", webApp.DisplayName);
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPJobDefinition value = webApp.JobDefinitions.GetValue<SearchChangeLogGeneratorJobDefinition>("SearchChangeLogGeneratorJobDefinition");
				if (value != null)
				{
					value.Delete();
					ULS.SendTraceTag(2478163u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "RemoveSearchChangeLogGeneratorJobDefinition: Search ChangeLog Generator job deleted: '{0}'", webApp.DisplayName);
				}
				else
				{
					ULS.SendTraceTag(2478164u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "RemoveSearchChangeLogGeneratorJobDefinition: Search ChangeLog Generator timer job does not exist: '{0}'", webApp.DisplayName);
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2478165u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "RemoveSearchChangeLogGeneratorJobDefinition: failed with exception: {0}.", ex.ToString());
			throw;
		}
	}

	private static void AddSearchChangeLogGeneratorJobDefinition(SPWebApplication webApp)
	{
		ULS.SendTraceTag(1585732u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Creating Search ChangeLog Generator job for Web Application:'{0}'.", webApp.DisplayName);
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPJobDefinition sPJobDefinition = webApp.WebService.JobDefinitions.GetValue<SearchChangeLogGeneratorJobDefinition>("SearchChangeLogGeneratorJobDefinition");
				if (sPJobDefinition == null)
				{
					sPJobDefinition = new SearchChangeLogGeneratorJobDefinition(webApp.WebService, null, SPJobLockType.Job)
					{
						Schedule = new SPMinuteSchedule
						{
							BeginSecond = 0,
							Interval = 5
						}
					};
					ULS.SendTraceTag(1585733u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Search ChangeLog Generator job created: '{0}'", webApp.DisplayName);
				}
				else
				{
					ULS.SendTraceTag(1585734u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Search ChangeLog Generator timer job existed: '{0}'", webApp.DisplayName);
				}
				sPJobDefinition.IsDisabled = false;
				sPJobDefinition.Update();
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1585735u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Search ChangeLog Generator timer job creation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	private static void AddSchedulingJobDefinitions(SPWebApplication webApp)
	{
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPSchedule schedule = SPSchedule.FromString("every 1 minutes between 0 and 59");
				ApprovalJobDefinition value = webApp.JobDefinitions.GetValue<ApprovalJobDefinition>(ApprovalJobDefinition.DefaultTimerJobName);
				if (value == null)
				{
					value = webApp.JobDefinitions.GetValue<ApprovalJobDefinition>(ApprovalJobDefinition.ApprovalWorkItemGuid.ToString());
				}
				if (value == null)
				{
					ApprovalJobDefinition approvalJobDefinition = new ApprovalJobDefinition(webApp);
					approvalJobDefinition.Schedule = schedule;
					approvalJobDefinition.Update();
					ULS.SendTraceTag(1651193456u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created approval job definition.");
				}
				else
				{
					ULS.SendTraceTag(1651193457u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped creating approval job definition since it already exists.");
				}
				UnpublishJobDefinition value2 = webApp.JobDefinitions.GetValue<UnpublishJobDefinition>(UnpublishJobDefinition.DefaultTimerJobName);
				if (value2 == null)
				{
					value2 = webApp.JobDefinitions.GetValue<UnpublishJobDefinition>(UnpublishJobDefinition.UnpublishWorkItemGuid.ToString());
				}
				if (value2 == null)
				{
					UnpublishJobDefinition unpublishJobDefinition = new UnpublishJobDefinition(webApp);
					unpublishJobDefinition.Schedule = schedule;
					unpublishJobDefinition.Update();
					ULS.SendTraceTag(1651193458u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created unpublish job definition.");
				}
				else
				{
					ULS.SendTraceTag(1651193459u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped creating unpublish job definitions since it already exists.");
				}
				ULS.SendTraceTag(1651193460u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created scheduling job definitions.");
			});
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1651193461u, ULSCat.msoulscat_CMS_Provisioning, ex, "AddSchedulingJobDefinitions failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetString("ErrorProvisioningSchedulingJobDefinitions"), ex);
		}
	}

	internal static void AddVariationSpawningJobDefinitions(SPWebApplication webApp, bool updateExisting)
	{
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPMinuteSchedule schedule = new SPMinuteSchedule
				{
					BeginSecond = 0,
					EndSecond = 59,
					Interval = 15
				};
				SPMinuteSchedule schedule2 = new SPMinuteSchedule
				{
					BeginSecond = 0,
					EndSecond = 59,
					Interval = 30
				};
				SPHourlySchedule schedule3 = new SPHourlySchedule
				{
					BeginMinute = 0,
					EndMinute = 59
				};
				bool flag = false;
				PropogateVariationPageJobDefinition propogateVariationPageJobDefinition = webApp.JobDefinitions.GetValue<PropogateVariationPageJobDefinition>(PropogateVariationPageJobDefinition.DefaultTimerJobName);
				if (propogateVariationPageJobDefinition == null)
				{
					propogateVariationPageJobDefinition = webApp.JobDefinitions.GetValue<PropogateVariationPageJobDefinition>(PropogateVariationPageJobDefinition.PropogateVariationPageWorkItemGuid.ToString());
				}
				if (propogateVariationPageJobDefinition == null)
				{
					propogateVariationPageJobDefinition = new PropogateVariationPageJobDefinition(webApp);
					flag = true;
					ULS.SendTraceTag(1651193462u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created propagate variations page job definition.");
				}
				if (propogateVariationPageJobDefinition != null && (updateExisting || flag))
				{
					propogateVariationPageJobDefinition.Schedule = schedule;
					propogateVariationPageJobDefinition.Update();
					ULS.SendTraceTag(75676u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Propagate variations page definitions schedule updated to 15 minutes.");
				}
				else
				{
					ULS.SendTraceTag(1651193463u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped creating/updating propagate variations page definitions since it already exists.");
				}
				flag = false;
				SpawnSitesJobDefinition spawnSitesJobDefinition = webApp.JobDefinitions.GetValue<SpawnSitesJobDefinition>(SpawnSitesJobDefinition.DefaultTimerJobName);
				if (spawnSitesJobDefinition == null)
				{
					spawnSitesJobDefinition = webApp.JobDefinitions.GetValue<SpawnSitesJobDefinition>(SpawnSitesJobDefinition.SpawnSitesWorkItemGuid.ToString());
				}
				if (spawnSitesJobDefinition == null)
				{
					spawnSitesJobDefinition = new SpawnSitesJobDefinition(webApp);
					flag = true;
					ULS.SendTraceTag(1651193464u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created spawn variations site job definition.");
				}
				if (spawnSitesJobDefinition != null && (flag || updateExisting))
				{
					spawnSitesJobDefinition.Schedule = schedule2;
					spawnSitesJobDefinition.Update();
					ULS.SendTraceTag(75677u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Spawn variations site definitions schedule updated to every 30 minutes.");
				}
				else
				{
					ULS.SendTraceTag(1651193465u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped creating spawn variations site definitions since it already exists.");
				}
				flag = false;
				CreateVariationHierarchiesJobDefinition createVariationHierarchiesJobDefinition = webApp.JobDefinitions.GetValue<CreateVariationHierarchiesJobDefinition>(CreateVariationHierarchiesJobDefinition.DefaultTimerJobName);
				if (createVariationHierarchiesJobDefinition == null)
				{
					createVariationHierarchiesJobDefinition = webApp.JobDefinitions.GetValue<CreateVariationHierarchiesJobDefinition>(CreateVariationHierarchiesJobDefinition.CreateVariationHierarchiesWorkItemGuid.ToString());
				}
				if (createVariationHierarchiesJobDefinition == null)
				{
					createVariationHierarchiesJobDefinition = new CreateVariationHierarchiesJobDefinition(webApp);
					flag = true;
					ULS.SendTraceTag(1651914090u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created create variations hierarchies job definition.");
				}
				if (createVariationHierarchiesJobDefinition != null && (flag || updateExisting))
				{
					createVariationHierarchiesJobDefinition.Schedule = schedule3;
					createVariationHierarchiesJobDefinition.Update();
					ULS.SendTraceTag(75678u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Create Hierarchies job definition schedule updated to every hour.");
				}
				else
				{
					ULS.SendTraceTag(1651914091u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Skipped creating create variations hierarchies definitions since it already exists.");
				}
				ULS.SendTraceTag(1651193466u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Created variation page and site spawn job definition.");
			});
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1651193648u, ULSCat.msoulscat_CMS_Provisioning, ex, "AddVariationSpawningJobDefinitions failed.");
			throw ProvisioningHelper.HandleProvisioningError(Resources.GetString("ErrorProvisioningVariationSpawningJobDefinitions"), ex);
		}
	}

	internal static void RemoveVariationJobs(SPWebApplication webApp, SPLog log)
	{
		CommonUtilities.ConfirmNotNull(webApp, "webApp");
		log?.Info($"Enter: Removing obsolete V4 Variation Jobs for {webApp.Name}");
		CreateVariationSiteJobDefinition value = webApp.JobDefinitions.GetValue<CreateVariationSiteJobDefinition>(CreateVariationSiteJobDefinition.DefaultTimerJobName);
		if (value == null)
		{
			value = webApp.JobDefinitions.GetValue<CreateVariationSiteJobDefinition>(CreateVariationSiteJobDefinition.CreateVariationSiteWorkItemGuid.ToString());
		}
		if (value == null)
		{
			ULS.SendTraceTag(75682u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "Create Variation Site job definition could not be found. Unable to delete job definition. ");
			log?.Info("Create Variation Site job definition could not be found. Unable to delete job definition.");
		}
		else
		{
			value.Delete();
			ULS.SendTraceTag(75683u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Create Variation Site job is obsolete. The scheduled job was deleted.");
			log?.Info("Create Variation Site job definition was found and deleted.");
		}
		log?.Info($"Leave: Removing obsolete V4 Variation Jobs for {webApp.Name}");
	}

	private static void AddPersistedNavTermSetSyncJobDefinition(SPWebApplication webApp)
	{
		ULS.SendTraceTag(1417885u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Creating PersistedNavTermSetSyncJob for Web Application:'{0}'.", webApp.DisplayName);
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPJobDefinition value = webApp.JobDefinitions.GetValue<PersistedNavigationTermSetSyncJobDefinition>("PersistedNavTermSetSyncJob");
				if (value == null)
				{
					value = new PersistedNavigationTermSetSyncJobDefinition(webApp);
					value.Schedule = new SPHourlySchedule
					{
						BeginMinute = 0,
						EndMinute = 59
					};
					value.Update();
					ULS.SendTraceTag(1417886u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "PersistedNavTermSetSyncJob for Web Application created: '{0}'", webApp.DisplayName);
				}
				else
				{
					ULS.SendTraceTag(1417887u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "PersistedNavTermSetSyncJob existed: '{0}'", webApp.DisplayName);
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1417888u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "PersistedNavTermSetSyncJob creation failed. Exception: {0}.", ex.ToString());
			throw;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.PublishingTimerJobsFeaturehandler" /> object.</summary>
	public PublishingTimerJobsFeatureHandler()
	{
	}
}
