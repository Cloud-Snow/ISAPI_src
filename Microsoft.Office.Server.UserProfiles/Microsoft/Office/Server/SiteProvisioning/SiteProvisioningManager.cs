using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SiteProvisioning;

internal abstract class SiteProvisioningManager<Context> : Microsoft.Office.Server.SiteProvisioning.BaseSiteProvisioningManager where Context : Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext
{
	protected enum SiteReconnectResult
	{
		Success,
		Conflict,
		NoSiteFound
	}

	private const int siteNamingLimit = 3;

	private const int siteNamingExceptionalLimit = 4;

	protected Context provCtx;

	protected virtual int InitCompatibilityLevel()
	{
		if (provCtx.RootSite == null)
		{
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.RootSiteEmpty);
		}
		return GetEffectiveCompatibilityLevel();
	}

	protected virtual Guid InitCorrelationId()
	{
		return Guid.Empty;
	}

	protected virtual string InitDenyPermissionsMaskGroupId()
	{
		if (!string.IsNullOrEmpty(provCtx.DenyPermissionsMaskGroupId))
		{
			return provCtx.DenyPermissionsMaskGroupId;
		}
		return provCtx.WebTemplate;
	}

	protected virtual string InitDescription()
	{
		return provCtx.Description;
	}

	protected abstract Uri InitDesiredAbsoluteUri();

	protected virtual int InitLcid()
	{
		int num = provCtx.Lcid;
		if (num == 0 && provCtx.RootSite != null && provCtx.RootSite.RootWeb != null)
		{
			num = checked((int)provCtx.RootSite.RootWeb.Language);
		}
		return num;
	}

	protected virtual string InitOwner()
	{
		if (string.IsNullOrEmpty(provCtx.Owner) && SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.CurrentUser != null)
		{
			return SPContext.Current.Web.CurrentUser.LoginName;
		}
		return provCtx.Owner;
	}

	protected virtual string InitOwnerEmail()
	{
		return provCtx.OwnerEmail;
	}

	protected virtual string InitOwnerName()
	{
		return provCtx.OwnerName;
	}

	protected virtual string InitQuotaTemplate()
	{
		string result = null;
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.QuotaToUsage))
		{
			result = StringResourceManager.GetStringUsingInstalledLanguage("SiteAdminPersonalSite_QuotaTemplateName_Text");
		}
		return result;
	}

	protected virtual bool InitShareByEmailEnabled()
	{
		return false;
	}

	protected virtual bool InitIsShareByEmailGuestUser()
	{
		return false;
	}

	protected abstract Uri InitRootSiteUri();

	protected virtual string InitSecondaryOwner()
	{
		return provCtx.SecondaryOwner;
	}

	protected abstract string InitTitle();

	protected abstract string InitWebTemplate();

	protected abstract void GetCreateSiteMonitorTags(out uint startTag, out uint successTag, out uint unexpectedFailureTag, out uint expectedFailureTag);

	protected virtual void RunPreEnqueueingTasks()
	{
	}

	protected virtual void RunPostEnqueueingTasks()
	{
	}

	protected virtual SiteReconnectResult RunPreProvisioningTasks(out SPSite existingSite)
	{
		existingSite = null;
		return SiteReconnectResult.NoSiteFound;
	}

	protected virtual void RunPostProvisioningTasks(SPSite newSite, SPWeb newRootWeb, SPMonitoredScope scope, ref string strError)
	{
	}

	protected virtual void HandleProvisioningException(Exception e)
	{
	}

	protected virtual bool CanSiteReconnect(SPSite site)
	{
		SPUser sPUser = null;
		try
		{
			sPUser = site.Owner;
		}
		catch
		{
		}
		string text = string.Empty;
		string value = string.Empty;
		if (sPUser != null && !string.IsNullOrEmpty(sPUser.LoginName))
		{
			text = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(sPUser.LoginName);
		}
		if (provCtx.Owner != null)
		{
			value = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(provCtx.Owner);
		}
		if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(value) && text.Equals(value, StringComparison.OrdinalIgnoreCase) && StringSupport.StringCompareInvariantCulture(site.RootWeb.WebTemplate, Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.StripVersionFromWebTemplateId(provCtx.WebTemplate), ignoreCase: true) == 0)
		{
			ULS.SendTraceTag(7223185u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Username matches with another user [{1}], using ({2}) as the url for ({0})'s mysite.", provCtx.Owner, text, site.Url);
			return true;
		}
		ULS.SendTraceTag(7223186u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Username conflicts with another user [{1}], could not use ({2}) as the url for ({0})'s mysite.", provCtx.Owner, text, site.Url);
		return false;
	}

	protected virtual Uri GetNextAbsoluteUri(int attemptIndex)
	{
		if (attemptIndex == 0)
		{
			return provCtx.DesiredAbsoluteUri;
		}
		string text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(provCtx.DesiredAbsoluteUri.ToString());
		if (attemptIndex < 3)
		{
			text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text + attemptIndex);
			return new Uri(text);
		}
		if (attemptIndex == 3)
		{
			text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(text + SPUtility.GetShortGuid(Guid.NewGuid()).ToUpperInvariant());
			ULS.SendTraceTag(7223187u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "Username forced to be a random GUID for url {0}", new object[1] { text }));
			return new Uri(text);
		}
		string text2 = string.Format(CultureInfo.InvariantCulture, "Username conflict unable to be resolved for user {0} for url {1}", new object[2] { provCtx.Owner, text });
		ULS.SendTraceTag(7223188u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, text2);
		Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException ex = new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SiteNamingConflict, null, text2);
		ULSEvent.eventOsrvSiteProvisioningFailure.Send(provCtx.Owner, text, text2);
		throw ex;
	}

	protected virtual void ReconnectToSite(SPSite existingSite)
	{
	}

	internal override void CreateSite()
	{
		SPSite createdSite = null;
		try
		{
			CreateSite(out createdSite);
		}
		finally
		{
			createdSite?.Dispose();
		}
	}

	internal void CreateSite(out SPSite createdSite)
	{
		SPSite returnedSite = null;
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("managerType", GetType().GUID);
		dictionary.Add("workItemId", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null);
		dictionary.Add("isShareByEmailGuestUser", provCtx.IsShareByEmailGuestUser);
		SPReliabilityMonitor monitor = new SPReliabilityMonitor("SiteProvisioningManager:CreateSite", TaggingUtilities.ReserveTag(7463378u), TaggingUtilities.ReserveTag(7463379u), TaggingUtilities.ReserveTag(7463380u), SPLogType.Engagement, dictionary);
		try
		{
			GetCreateSiteMonitorTags(out var startTag, out var successTag, out var unexpectedFailureTag, out var expectedFailureTag);
			SPReliabilityMonitor managerSpecificMonitor = new SPReliabilityMonitor("SiteProvisioningManager:ManagerSpecificEventualSuccess", startTag, successTag, unexpectedFailureTag);
			try
			{
				ref Context reference = ref provCtx;
				Guid correlationId = InitCorrelationId();
				reference.CorrelationId = correlationId;
				Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.RunWithCorrelationId(provCtx.CorrelationId, delegate
				{
					CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
					CultureInfo currentUICulture = Thread.CurrentThread.CurrentUICulture;
					bool flag = provCtx.RootSite == null;
					try
					{
						using SPMonitoredScope scope = new SPMonitoredScope("SiteInstantiationManager:CreateSite", 60000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter(), new SPCPUCycleCounter());
						LogProvisioningStart();
						switch (RunPreProvisioningGeneralChecks(out returnedSite))
						{
						case SiteReconnectResult.Conflict:
							throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.PreCreationException);
						default:
						{
							int siteNamingIndex = 0;
							while (true)
							{
								if (GetSiteUrl(shouldReconnect: true, ref siteNamingIndex, out var siteUri))
								{
									using (new SPMonitoredScope("SiteInstantiationManager:ReconnectToSite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
									{
										using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteInstantiationManager:ReconnectToSite", 6146064u, 6146065u, 6566211u, SPLogType.Engagement, new Dictionary<string, object>
										{
											{
												"managerType",
												GetType().GUID
											},
											{
												"workItemId",
												(provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null
											}
										});
										try
										{
											returnedSite = new SPSite(siteUri.OriginalString);
											ReconnectToSite(returnedSite);
										}
										catch (Exception ex)
										{
											sPReliabilityMonitor.UnexpectedFailure(ex);
											ULS.SendExceptionTag(7223191u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteProvisioningManager exception in virtual method at ReconnectToSite for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
											throw;
										}
										sPReliabilityMonitor.Success();
									}
								}
								else
								{
									try
									{
										returnedSite = CreateSiteCore(siteUri);
									}
									catch (Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException ex2)
									{
										if (ex2.InnerException == null || !Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.IsExistingSiteException(ex2.InnerException))
										{
											throw;
										}
										ULS.SendTraceTag(7223192u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "CreateSiteCore failed with Exception for duplicate site row. Url: [{0}], Exception: {1}.", siteUri.ToString(), ex2.ToString());
										continue;
									}
									RunPostProvisioningGeneralTasks(returnedSite, scope);
								}
								break;
							}
							RecordPerformanceData(scope);
							break;
						}
						case SiteReconnectResult.Success:
							break;
						}
					}
					catch (Exception e)
					{
						LogProvisioningFailure(monitor, e, managerSpecificMonitor, expectedFailureTag);
						try
						{
							HandleProvisioningException(e);
						}
						catch (Exception ex3)
						{
							ULS.SendExceptionTag(7223194u, ULSCat.msoulscat_SiteProvisioning, ex3, "SiteProvisioningManager exception in virtual method at HandleProvisioningException for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
							throw;
						}
						throw;
					}
					finally
					{
						Thread.CurrentThread.CurrentCulture = currentCulture;
						Thread.CurrentThread.CurrentUICulture = currentUICulture;
						if (flag)
						{
							DisposeRootSite();
						}
						ULS.PerfmonIncrement(PCID.InProgressCreations, -1L);
						ULS.SendTraceTag(7223195u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Verbose, "SiteProvisioningManager.CreateSite (END): '{0}'.", provCtx.Owner);
					}
				});
				createdSite = returnedSite;
				managerSpecificMonitor.Success();
				monitor.Success();
			}
			finally
			{
				if (managerSpecificMonitor != null)
				{
					((IDisposable)managerSpecificMonitor).Dispose();
				}
			}
		}
		finally
		{
			if (monitor != null)
			{
				((IDisposable)monitor).Dispose();
			}
		}
	}

	internal void EnqueueWorkItem(bool isInteractive, out Guid workItemType)
	{
		Guid wiType = Guid.Empty;
		bool isResponsibleForRootSite = provCtx.RootSite == null;
		InitCorrelationId();
		Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.RunWithCorrelationId(provCtx.CorrelationId, delegate
		{
			try
			{
				InitializeCoreContext();
				try
				{
					RunPreEnqueueingTasks();
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(7223196u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteProvisioningManager exception in virtual method at RunPreEnqueueingTasks for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
					throw;
				}
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2))
				{
					Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.AddWorkItem(provCtx, isInteractive, out wiType);
				}
				else
				{
					Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext mySiteProvisioningContext = provCtx as Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext;
					Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.AddWorkItem(mySiteProvisioningContext.Profile, isInteractive, out wiType);
				}
				if (Guid.Empty != wiType)
				{
					try
					{
						RunPostEnqueueingTasks();
						return;
					}
					catch (Exception ex2)
					{
						ULS.SendExceptionTag(7223197u, ULSCat.msoulscat_SiteProvisioning, ex2, "SiteProvisioningManager exception in virtual method at RunPostEnqueueingTasks for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
						throw;
					}
				}
			}
			catch (Exception ex3)
			{
				ULS.SendExceptionTag(7898831u, ULSCat.msoulscat_SiteProvisioning, ex3, "SiteProvisioningManager.EnqueueWorkItem failure for owner '{0}' for prov manager: ({1}) '{2}'", (provCtx != null) ? provCtx.Owner : string.Empty, GetType().GUID, GetType().Name);
				throw;
			}
			finally
			{
				if (isResponsibleForRootSite)
				{
					DisposeRootSite();
				}
			}
		});
		workItemType = wiType;
	}

	internal Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState DequeueAndCreateSite(Guid workItemType)
	{
		SPSite createdSite;
		Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState result = DequeueAndCreateSite(workItemType, out createdSite);
		createdSite?.Dispose();
		return result;
	}

	internal Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState DequeueAndCreateSite(Guid workItemType, out SPSite createdSite)
	{
		Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState provState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
		Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx = null;
		bool syncProvisioningTriggered = false;
		SPSite returnedSite = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			try
			{
				using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteProvisioningManager:DequeueAndCreateSite", TaggingUtilities.ReserveTag(7463381u), TaggingUtilities.ReserveTag(7463382u), TaggingUtilities.ReserveTag(7463383u), SPLogType.Engagement, new Dictionary<string, object> { 
				{
					"managerType",
					GetType().GUID
				} });
				SPMonitoredScope scope = new SPMonitoredScope("SiteProvisioningManager:DequeueAndCreateSite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter());
				try
				{
					InitializeCoreContext();
					ref Context reference = ref provCtx;
					int compatibilityLevel = InitCompatibilityLevel();
					reference.CompatibilityLevel = compatibilityLevel;
					ref Context reference2 = ref provCtx;
					int lcid = InitLcid();
					reference2.Lcid = lcid;
					syncProvisioningTriggered = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningManager.DequeueWorkItem(provCtx, workItemType, out provState, out timerJobCtx);
					if (syncProvisioningTriggered)
					{
						provState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
						InitCorrelationId();
						Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.RunWithCorrelationId(provCtx.CorrelationId, delegate
						{
							ULS.PerfmonIncrement(PCID.SynchronousRequestsCount, 1L);
							Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.RecordWorkItemPerformance(timerJobCtx);
							CreateSite(out returnedSite);
							Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.RunPostProcessingTasks(timerJobCtx, provCtx.RootSite);
							provState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Created;
							ULS.PerfmonIncrement(PCID.SynchronousRequestsSuccessCount, 1L);
							ULS.PerfmonSet(PCID.SynchronousRequestsSuccessProcessingTime, Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.GetExecutionTime(scope));
						});
						sPReliabilityMonitor.Success();
					}
					else
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(8729760u), "Cannot currently synchronously provision this site. It will remain in the async queue.");
					}
				}
				finally
				{
					if (scope != null)
					{
						((IDisposable)scope).Dispose();
					}
				}
			}
			catch (Exception e)
			{
				provState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningManager.HandleProvisioningException(provCtx, timerJobCtx, e);
				ULS.PerfmonIncrement(PCID.SynchronousRequestsFailureCount, 1L);
			}
			finally
			{
				if (syncProvisioningTriggered)
				{
					Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningManager.OnWorkItemProcessed();
				}
				DisposeRootSite();
			}
		});
		createdSite = returnedSite;
		return provState;
	}

	internal Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState SynchronouslyCreateSite(out SPSite site)
	{
		EnqueueWorkItem(isInteractive: true, out var workItemType);
		return DequeueAndCreateSite(workItemType, out site);
	}

	protected SiteReconnectResult TestIfSiteCanReconnect(Uri fullUri, string relativeUrl)
	{
		bool isIncompleteSite = false;
		SPSite siteIfExists = GetSiteIfExists(fullUri, out isIncompleteSite);
		if (isIncompleteSite)
		{
			return SiteReconnectResult.Conflict;
		}
		try
		{
			if (siteIfExists != null)
			{
				siteIfExists.CatchAccessDeniedException = false;
				SPWeb rootWeb = siteIfExists.RootWeb;
				if (UrlUtility.EnsureTrailingSlash(rootWeb.ServerRelativeUrl).StartsWith(relativeUrl, StringComparison.OrdinalIgnoreCase))
				{
					try
					{
						if (CanSiteReconnect(siteIfExists))
						{
							return SiteReconnectResult.Success;
						}
						return SiteReconnectResult.Conflict;
					}
					catch (Exception ex)
					{
						ULS.SendExceptionTag(7223198u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteProvisioningManager exception in virtual method at CanSiteReconnect for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
						throw;
					}
				}
			}
			return SiteReconnectResult.NoSiteFound;
		}
		finally
		{
			siteIfExists?.Dispose();
		}
	}

	private void LogNullity(object obj, string name)
	{
		ULS.SendTraceTag(8258711u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, name + ": " + ((obj == null) ? "NULL" : obj));
	}

	private void LogProvisioningStart()
	{
		if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvNullRefLog))
		{
			LogNullity(provCtx, "provCtx");
			if (provCtx != null)
			{
				LogNullity(provCtx.TimerJobContext, "provCtx.TimerJobContext");
				LogNullity(provCtx.Owner, "provCtx.Owner");
				LogNullity(provCtx.RetryCount, "provCtx.RetryCount");
				if (provCtx.TimerJobContext != null)
				{
					LogNullity(provCtx.TimerJobContext.WorkItem, "provCtx.TimerJobContext.WorkItem");
					if (provCtx.TimerJobContext.WorkItem != null)
					{
						LogNullity(provCtx.TimerJobContext.WorkItem.Created, "provCtx.TimerJobContext.WorkItem.Created");
						LogNullity(provCtx.TimerJobContext.WorkItem.Type, "provCtx.TimerJobContext.WorkItem.Type");
						LogNullity(provCtx.TimerJobContext.WorkItem.DeliveryDate, "provCtx.TimerJobContext.WorkItem.DeliveryDate");
						LogNullity(provCtx.TimerJobContext.WorkItem.Id, "provCtx.TimerJobContext.WorkItem.Id");
					}
				}
				LogNullity(provCtx.ContentDatabase, "provCtx.ContentDatabase");
				if (provCtx.ContentDatabase != null)
				{
					LogNullity(provCtx.ContentDatabase.Name, "provCtx.ContentDatabase.Name");
					LogNullity(provCtx.ContentDatabase.Id, "provCtx.ContentDatabase.Id");
				}
				LogNullity(GetType(), "this.GetType()");
				if (GetType() != null)
				{
					LogNullity(GetType().GUID, "this.GetType().GUID");
					LogNullity(GetType().Name, "this.GetType().Name");
				}
			}
		}
		DateTime utcNow = DateTime.UtcNow;
		bool flag = provCtx.TimerJobContext != null;
		double num = (flag ? utcNow.Subtract(provCtx.TimerJobContext.WorkItem.Created).TotalSeconds : 0.0);
		if (num < 0.0)
		{
			num = 0.0;
		}
		ULS.SendTraceTag(7223189u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[START]SiteProvisioningManager:CreateSite started for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}). This item was in the queue for current(UTC'{5}') - Created(UTC'{6}') = ({7}) seconds. DeliveryTime(UTC'{8}'). retry attempt {9} workitem Id: [{10}] for prov manager: ({11}) '{12}'.IsShareByEmailGuestUser: [{13}]", provCtx.Owner, flag ? provCtx.TimerJobContext.DisplayName : null, flag ? provCtx.TimerJobContext.WorkItem.Type.ToString() : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Name : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Id.ToString() : null, utcNow, flag ? provCtx.TimerJobContext.WorkItem.Created : utcNow, num, flag ? provCtx.TimerJobContext.WorkItem.DeliveryDate : utcNow, provCtx.RetryCount, flag ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name, provCtx.IsShareByEmailGuestUser);
	}

	private void LogProvisioningFailure(SPReliabilityMonitor monitor, Exception e, SPReliabilityMonitor managerSpecificMonitor, uint expectedFailureTag)
	{
		bool flag = provCtx.TimerJobContext != null;
		monitor.UnexpectedFailure(e);
		if (provCtx.RetryCount == 4)
		{
			managerSpecificMonitor.UnexpectedFailure(e);
		}
		else
		{
			managerSpecificMonitor.ExpectedFailure(expectedFailureTag, e);
		}
		ULS.PerfmonIncrement(PCID.ProcessWorkItemFailure, 1L);
		ULS.SendTraceTag(7223193u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "[FAIL]SiteProvisioningManager.CreateSite: Exception creating site for: '{0}' failed on retry attempt: {2} on Queue: [{3}], workitem Id: [{4}], site: [{5}], UserId: [{6}], prov manager: ({7}) '{8}'. Error Message: {1}", provCtx.Owner, e.ToString(), provCtx.RetryCount, flag ? provCtx.TimerJobContext.WorkItem.Type.ToString() : null, flag ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, provCtx.RootSiteUri, flag ? provCtx.TimerJobContext.WorkItem.UserId : (-1), GetType().GUID, GetType().Name);
	}

	private void LogProvisioningSuccess(SPSite newSite)
	{
		bool flag = provCtx.TimerJobContext != null;
		ULS.SendTraceTag(7223203u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[SUCCESS]SiteProvisioningManager.CreateSite successful for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}) on retry attempt: {5}, site: ({6}) workitem Id: [{7}] prov manager: ({8}) '{9}'", provCtx.Owner, flag ? provCtx.TimerJobContext.DisplayName : null, flag ? provCtx.TimerJobContext.WorkItem.Type.ToString() : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Name : null, (provCtx.ContentDatabase != null) ? provCtx.ContentDatabase.Id.ToString() : null, provCtx.RetryCount, newSite.Url, flag ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
	}

	private SiteReconnectResult RunPreProvisioningGeneralChecks(out SPSite existingSite)
	{
		existingSite = null;
		InitializeCoreContext();
		ref Context reference = ref provCtx;
		string secondaryOwner = InitSecondaryOwner();
		reference.SecondaryOwner = secondaryOwner;
		ref Context reference2 = ref provCtx;
		int compatibilityLevel = InitCompatibilityLevel();
		reference2.CompatibilityLevel = compatibilityLevel;
		Thread.CurrentThread.CurrentCulture = provCtx.RootSite.RootWeb.Locale;
		Thread.CurrentThread.CurrentUICulture = provCtx.RootSite.RootWeb.UICulture;
		ref Context reference3 = ref provCtx;
		int lcid = InitLcid();
		reference3.Lcid = lcid;
		ValidateLcid(provCtx.Lcid);
		ref Context reference4 = ref provCtx;
		string title = InitTitle();
		reference4.Title = title;
		ref Context reference5 = ref provCtx;
		string quotaTemplate = InitQuotaTemplate();
		reference5.QuotaTemplate = quotaTemplate;
		ref Context reference6 = ref provCtx;
		string ownerName = InitOwnerName();
		reference6.OwnerName = ownerName;
		ref Context reference7 = ref provCtx;
		string ownerEmail = InitOwnerEmail();
		reference7.OwnerEmail = ownerEmail;
		ref Context reference8 = ref provCtx;
		string description = InitDescription();
		reference8.Description = description;
		ref Context reference9 = ref provCtx;
		string denyPermissionsMaskGroupId = InitDenyPermissionsMaskGroupId();
		reference9.DenyPermissionsMaskGroupId = denyPermissionsMaskGroupId;
		ref Context reference10 = ref provCtx;
		bool shareByEmailEnabled = InitShareByEmailEnabled();
		reference10.ShareByEmailEnabled = shareByEmailEnabled;
		ref Context reference11 = ref provCtx;
		bool isShareByEmailGuestUser = InitShareByEmailEnabled();
		reference11.IsShareByEmailGuestUser = isShareByEmailGuestUser;
		SPUtility.ValidateFormDigest();
		SiteReconnectResult siteReconnectResult = SiteReconnectResult.NoSiteFound;
		try
		{
			return RunPreProvisioningTasks(out existingSite);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7223199u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteProvisioningManager exception in virtual method at RunPreProvisioningTasks for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
			throw;
		}
	}

	protected void InitializeCoreContext()
	{
		EnsureRootSite();
		ref Context reference = ref provCtx;
		string owner = InitOwner();
		reference.Owner = owner;
		ref Context reference2 = ref provCtx;
		Uri desiredAbsoluteUri = InitDesiredAbsoluteUri();
		reference2.DesiredAbsoluteUri = desiredAbsoluteUri;
		ref Context reference3 = ref provCtx;
		string webTemplate = InitWebTemplate();
		reference3.WebTemplate = webTemplate;
		ref Context reference4 = ref provCtx;
		Type type = GetType();
		reference4.ManagerType = type;
	}

	private void RunPreProvisioningElevatedChecks(Uri absoluteUri)
	{
		provCtx.RootSite.CatchAccessDeniedException = false;
		ValidateSelfServiceSiteCreation(absoluteUri);
	}

	private void RunPostProvisioningGeneralTasks(SPSite newSite, SPMonitoredScope scope)
	{
		string strError = string.Empty;
		string url = newSite.Url;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			newSite.CatchAccessDeniedException = false;
			newSite.AllowUnsafeUpdates = true;
			using (SPWeb sPWeb = newSite.OpenWeb())
			{
				sPWeb.AllowUnsafeUpdates = true;
				try
				{
					RunPostProvisioningTasks(newSite, sPWeb, scope, ref strError);
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(7223200u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteProvisioningManager exception in virtual method at RunPostProvisioningTasks for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
					throw;
				}
			}
			ULS.SendTraceTag(7223201u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Info] The content database selected for user: ({0}) at ({1}) is ({2}) id ({3}).", provCtx.Owner, newSite.Url, newSite.ContentDatabase.Name, newSite.ContentDatabase.Id);
		});
		if (strError.Length > 0)
		{
			ULS.SendTraceTag(7223202u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Personal site was created, but some settings were not applied ({0}, {1}): {2}.", provCtx.Owner, url, strError);
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.PostCreationException, null, strError);
		}
		LogProvisioningSuccess(newSite);
	}

	private void ValidateSelfServiceSiteCreation(Uri absoluteUri)
	{
		bool bIsSscEnabled = false;
		try
		{
			bool bRequireSecondaryContact = false;
			string strInclusionExclusions = string.Empty;
			provCtx.RootSite.GetSelfServiceSiteCreationSettings(out bIsSscEnabled, out bRequireSecondaryContact, out strInclusionExclusions);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7223232u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "CreateSite failed to GetSelfServiceSiteCreationSettings ({0}, {1}): {2}.", provCtx.Owner, absoluteUri.ToString(), ex);
		}
		if (!bIsSscEnabled)
		{
			ULS.SendTraceTag(7223233u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Failed to create site, self service site creation is not enabled on this virtual server ({0}, {1}).", provCtx.Owner, absoluteUri.ToString());
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SelfServiceSiteCreationNotEnabled);
		}
	}

	private void ValidateLcid(int lcid)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			bool flag = false;
			foreach (SPLanguage installedLanguage in provCtx.RootSite.RootWeb.RegionalSettings.InstalledLanguages)
			{
				if (installedLanguage.LCID == lcid)
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(7223234u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Failed to create personal site ({0}), desired language of {1} is not installed on this server for user: ({2}).", provCtx.DesiredAbsoluteUri.ToString(), lcid.ToString(CultureInfo.InvariantCulture), provCtx.Owner);
				throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.LanguageNotInstalled, null, null, isRetryable: false);
			}
		});
	}

	private void EnsureRootSite()
	{
		ref Context reference = ref provCtx;
		Uri rootSiteUri = InitRootSiteUri();
		reference.RootSiteUri = rootSiteUri;
		if (provCtx.RootSiteUri == null)
		{
			throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.RootSiteEmpty);
		}
		if (provCtx.RootSite == null)
		{
			try
			{
				ref Context reference2 = ref provCtx;
				SPSite rootSite = new SPSite(provCtx.RootSiteUri.ToString());
				reference2.RootSite = rootSite;
			}
			catch (FileNotFoundException ex)
			{
				string currentUserName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
				bool flag = SPFarm.Local.CurrentUserIsAdministrator();
				ULS.SendTraceTag(7223235u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "UserProfile.CreatePersonalSite: Exception instantiating mysite host {0}. Current user name is: {1}. Farm admin: {2}. Exception: {3}", provCtx.RootSiteUri, currentUserName, flag, ex.ToString());
				throw;
			}
		}
	}

	private int GetEffectiveCompatibilityLevel()
	{
		SPCompatibilityRange compatibilityRange = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetCompatibilityRange(provCtx.RootSite);
		int minCompatibilityLevel = compatibilityRange.MinCompatibilityLevel;
		int maxCompatibilityLevel = compatibilityRange.MaxCompatibilityLevel;
		int compatibilityLevel = provCtx.RootSite.CompatibilityLevel;
		int result = compatibilityLevel;
		if (compatibilityLevel > maxCompatibilityLevel)
		{
			result = maxCompatibilityLevel;
		}
		if (compatibilityLevel < minCompatibilityLevel)
		{
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append("Creating a Site at a compatibility level greater than the Root Site is not supported. ");
			stringBuilder.AppendLine("This error occurs when both the MinCompatibilityLevel and the MaxCompatibilityLevel of the WebApplication are set to the same value, and that value is greater than the Root Site compatibility level. ");
			stringBuilder.AppendLine("To fix this condition, either upgrade the Root Site so that it matches the MinCompatibilityLevel and MaxCompatibilityLevel of the WebApplication, ");
			stringBuilder.Append("or set the MinCompatibilityLevel of the WebApplication to the same value as the Root Site compatibility level.");
			ULS.SendTraceTag(7223236u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Error: Cannot create site for user {0}. {1}", provCtx.Owner, stringBuilder.ToString());
		}
		return result;
	}

	protected bool HasExistingSite(Uri siteUri, out SPSite site)
	{
		bool isIncompleteSite = false;
		site = GetSiteIfExists(siteUri, out isIncompleteSite);
		return site != null;
	}

	private SPSite GetSiteIfExists(Uri siteUri, out bool isIncompleteSite)
	{
		SPSite sPSite = null;
		isIncompleteSite = false;
		bool flag = true;
		try
		{
			if (siteUri != null)
			{
				Uri uri = new Uri(Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(siteUri.ToString()));
				if (SPSite.Exists(uri))
				{
					try
					{
						sPSite = new SPSite(uri.OriginalString);
					}
					catch (FileNotFoundException)
					{
					}
					catch (DirectoryNotFoundException)
					{
					}
					if (sPSite == null)
					{
						return null;
					}
					if (SPSite.Exists(uri, checkContentDb: true))
					{
						if (sPSite.RootWeb.Provisioned)
						{
							ULS.SendTraceTag(7976540u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Found valid personal site: [{0}] for [{1}]", siteUri, provCtx.Owner);
							flag = false;
							return sPSite;
						}
						ULS.SendTraceTag(7223237u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "A personal site already exists for user '{0}'. However, the RootWeb is NOT provisioned correctly.", provCtx.Owner);
						isIncompleteSite = true;
					}
					else
					{
						ULS.SendTraceTag(7223238u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "The personal site [{0}] for user '{1}' is only in cache and not in Content DB. Invalidating the cache.", uri, provCtx.Owner);
						SPSite.InvalidateCacheEntry(uri, sPSite.ID);
						if (SPSite.Exists(uri))
						{
							ULS.SendTraceTag(7223239u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "The personal site [{0}] for user '{1}' is a sitemap orphan and not in Content DB.", uri, provCtx.Owner);
							isIncompleteSite = true;
						}
					}
				}
			}
			return null;
		}
		finally
		{
			if (flag && sPSite != null)
			{
				sPSite.Dispose();
				sPSite = null;
			}
		}
	}

	internal bool GetNewSiteUrl(out string relativeUrl, out string absoluteUrl)
	{
		int siteNamingIndex = 0;
		bool flag = false;
		try
		{
			InitializeCoreContext();
			flag = !GetSiteUrl(shouldReconnect: false, ref siteNamingIndex, out var siteUri);
			absoluteUrl = siteUri.ToString();
			relativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(siteUri);
			return flag;
		}
		finally
		{
			DisposeRootSite();
		}
	}

	internal bool GetSiteUrl(bool shouldReconnect, ref int siteNamingIndex, out Uri siteUri)
	{
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteProvisioningManager:GetSiteUrl", 6146062u, 6146063u, 6566210u, provCtx.Owner, default(Guid));
			SiteReconnectResult siteReconnectResult = SiteReconnectResult.Conflict;
			siteUri = null;
			while (siteReconnectResult != SiteReconnectResult.NoSiteFound && siteNamingIndex < 4)
			{
				try
				{
					siteUri = GetNextAbsoluteUri(siteNamingIndex);
				}
				catch (Exception ex)
				{
					ULS.SendExceptionTag(7223241u, ULSCat.msoulscat_SiteProvisioning, ex, "SiteProvisioningManager exception in virtual method at GetNextAbsoluteUri for workitem Id: [{0}] prov manager: ({1}) '{2}'", (provCtx.TimerJobContext != null) ? provCtx.TimerJobContext.WorkItem.Id.ToString() : null, GetType().GUID, GetType().Name);
					throw;
				}
				if (null == siteUri)
				{
					string text = "SiteProvisioningManager:GetSiteUrl -- siteUri returned null from GetNextAbsoluteUri, which indicates that no further URLs should be tried.";
					ULS.SendTraceTag(7223242u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, text);
					siteReconnectResult = SiteReconnectResult.Conflict;
					throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SiteNamingConflict, null, text, isRetryable: false);
				}
				string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(siteUri);
				ULS.SendTraceTag(7223243u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Processing] CreatePersonalSite: Testing for personal site: ({0}) for user: ({1}).", siteUri.ToString(), provCtx.Owner);
				siteReconnectResult = TestIfSiteCanReconnect(siteUri, serverRelativeUrl);
				if (shouldReconnect && siteReconnectResult == SiteReconnectResult.Success)
				{
					ULS.SendTraceTag(7223244u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Site successfully reconnected, with url {0} for user: ({1}).", siteUri.ToString(), provCtx.Owner);
					sPReliabilityMonitor.Success();
					return true;
				}
				switch (siteReconnectResult)
				{
				case SiteReconnectResult.Success:
					ULS.SendTraceTag(7223245u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Site found when not expecting one at url ({0}) for user: ({1}), moving on to the next available url", siteUri.ToString(), provCtx.Owner);
					break;
				case SiteReconnectResult.Conflict:
					ULS.SendTraceTag(7223246u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Site name format collision, attempted url {0} for user: ({1}).", siteUri.ToString(), provCtx.Owner);
					break;
				}
				siteNamingIndex++;
			}
			sPReliabilityMonitor.Success();
			ULS.SendTraceTag(7223247u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Site not found, creating for url {0} for user: ({1}).", siteUri.ToString(), provCtx.Owner);
			return false;
		}
	}

	private SPSite CreateSiteCore(Uri absoluteUri)
	{
		SPSite newSite = null;
		ULS.SendTraceTag(7223248u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Processing] Attempting to create personal site at ({0}) for user: ({1}).", absoluteUri.ToString(), provCtx.Owner);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			RunPreProvisioningElevatedChecks(absoluteUri);
			SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteProvisioningManager:CreateSiteCore", 6146055u, 6566179u, 6566208u, provCtx.Owner, default(Guid));
			try
			{
				using SPSite sPSite = GetElevatedRootSite(absoluteUri);
				using (new SPMonitoredScope("SiteProvisioningManager:SelfServiceCreateSite", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
				{
					SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters
					{
						SiteUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(absoluteUri.ToString()),
						Title = provCtx.Title,
						Description = provCtx.Description,
						LCID = checked((uint)provCtx.Lcid),
						CompatibilityLevel = provCtx.CompatibilityLevel,
						WebTemplate = provCtx.WebTemplate,
						OwnerLogin = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetClaimsEnabledOwnerLogin(provCtx.Owner, sPSite),
						OwnerName = provCtx.OwnerName,
						OwnerEmail = provCtx.OwnerEmail,
						SecondaryContactLogin = provCtx.SecondaryOwner,
						SecondaryContactName = null,
						SecondaryContactEmail = null,
						QuotaTemplate = provCtx.QuotaTemplate,
						SiteSubscription = provCtx.RootSite.SiteSubscription
					};
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvSiteMaster))
					{
						sPSiteCollectionAddParameters.CreateFromSiteMaster = !provCtx.CreateWithoutSiteMaster;
					}
					else
					{
						sPSiteCollectionAddParameters.CreateFromSiteMaster = true;
					}
					sPSiteCollectionAddParameters.ContentDatabase = provCtx.ContentDatabase;
					sPSiteCollectionAddParameters.DenyPermMaskGroupId = provCtx.DenyPermissionsMaskGroupId;
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.AuthZenOneDriveForGuestUsers))
					{
						sPSiteCollectionAddParameters.ShareByEmailEnabled = provCtx.ShareByEmailEnabled;
					}
					newSite = sPSite.SelfServiceCreateSite(sPSiteCollectionAddParameters);
					sPReliabilityMonitor.Success();
				}
			}
			catch (Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException ex)
			{
				sPReliabilityMonitor.ExpectedFailure(6146058u, ex);
				ULSEvent.eventOsrvSiteProvisioningFailure.Send(provCtx.Owner, absoluteUri.ToString(), ex.ToString());
				throw;
			}
			catch (Exception ex2)
			{
				sPReliabilityMonitor.UnexpectedFailure(ex2);
				ULSEvent.eventOsrvSiteProvisioningFailure.Send(provCtx.Owner, absoluteUri.ToString(), ex2.ToString());
				ULS.SendTraceTag(7223251u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "Failed to create site ({0}, {1}): {2}.", provCtx.Owner, absoluteUri.ToString(), ex2);
				throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SelfServiceSiteCreate, ex2);
			}
			finally
			{
				sPReliabilityMonitor.Dispose();
			}
		});
		return newSite;
	}

	private SPSite GetElevatedRootSite(Uri absoluteUri)
	{
		SPSite sPSite = null;
		if (provCtx.RootSite.HostHeaderIsSiteName)
		{
			sPSite = new SPSite(SPUtility.GetFullUrl(provCtx.RootSite, "/"));
		}
		else
		{
			sPSite = provCtx.RootSite.WebApplication.Sites["/"];
			if (sPSite == null)
			{
				ULS.SendTraceTag(7223252u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "Failed to get root site so unable to create personal site ({0}, {1}). Create a root site on your server and try again.", provCtx.Owner, absoluteUri.ToString());
				throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.ElevatedRootSiteNotFound);
			}
		}
		return sPSite;
	}

	private void RecordPerformanceData(SPMonitoredScope scope)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (ISPPerformanceMonitor monitor in scope.Monitors)
		{
			if (monitor is SPSqlQueryCounter sPSqlQueryCounter)
			{
				stringBuilder.AppendFormat("<SQLQueryCounter: [TotalDuration: ({0})], [TotalQueryCount: ({1})], [IsExcessive: ({2})].>", sPSqlQueryCounter.TotalDuration, sPSqlQueryCounter.TotalQueryCount, sPSqlQueryCounter.ValueIsExcessive);
				continue;
			}
			stringBuilder.AppendFormat("<[Name: ({0})], [Value: ({1})], [IsExcessive: ({2})].>", monitor.Name, monitor.Value, monitor.ValueIsExcessive);
			if (monitor is SPExecutionTimeCounter sPExecutionTimeCounter)
			{
				double num = Convert.ToDouble(sPExecutionTimeCounter.Value, CultureInfo.InvariantCulture);
				if (num > 40000.0)
				{
					ULS.SendTraceTag(7223253u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "[Long execution] CreateSite for user ({0}): took longer than 40 seconds: ({1}).", provCtx.Owner, num);
				}
			}
		}
		ULS.SendTraceTag(7223254u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Perf] MonitoredScope Info for user: ({0}): {1}", provCtx.Owner, stringBuilder.ToString());
		ULS.PerfmonIncrement(PCID.ProcessWorkItemSuccess, 1L);
	}

	protected void DisposeRootSite()
	{
		if (provCtx.RootSite != null)
		{
			provCtx.RootSite.Close();
		}
	}
}
