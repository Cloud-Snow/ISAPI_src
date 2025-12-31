using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Web;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.AppManagement;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Email;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[ClassInterface(ClassInterfaceType.None)]
[Guid("BDEADF25-C265-11d0-BCED-00A0C90AB50F")]
internal class SPNativeConfigurationProvider : MarshalByRefObject, ISPNativeConfigurationProvider
{
	public static readonly string AttributeListDelimiter = ",";

	public static readonly string AttributeListDelimiterEncoded = "%2c";

	public static readonly string AttributeListSecondaryEncodedDelimiter = "%";

	public static readonly string AttributeListSecondaryEncodedDelimiterEncoded = "%25";

	private SPAntivirusSettings EffectiveAntivirusSettings
	{
		get
		{
			SPAntivirusSettings sPAntivirusSettings = null;
			if (SPFarm.Joined)
			{
				SPFarm local = SPFarm.Local;
				SPServiceCollection services = local.Services;
				SPWebService value = services.GetValue<SPWebService>();
				return value.AntivirusSettings;
			}
			return new SPAntivirusSettings();
		}
	}

	public void GetProperty(Guid id, int key, object arguments, out object value)
	{
		value = null;
		try
		{
			switch ((VnativeProperty)key)
			{
			case VnativeProperty.ApplicationPrincipalMaxRights:
				value = FindApplication(id).ApplicationPrincipalMaxRights;
				break;
			case VnativeProperty.ApplicationResponseUrls:
			{
				List<string> list = new List<string>();
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication14 = FindApplication(id);
					if (sPWebApplication14 != null)
					{
						foreach (SPUrlZone value8 in Enum.GetValues(typeof(SPUrlZone)))
						{
							list.Add(sPWebApplication14.GetResponseUri(value8).ToString());
						}
					}
				}
				value = list.ToArray();
				break;
			}
			case VnativeProperty.ADAccountCreationMode:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				SPWebApplication sPWebApplication15 = FindApplication(id);
				value = (sPWebApplication15.Parent as SPWebService).CreateActiveDirectoryAccounts;
				break;
			}
			case VnativeProperty.ADAccountDomain:
				value = SPWebService.ContentService.ActiveDirectoryDomain;
				break;
			case VnativeProperty.ADAccountOU:
				value = SPWebService.ContentService.ActiveDirectoryOrganizationalUnit;
				break;
			case VnativeProperty.ADEmailEnabled:
				value = FindApplication(id).SendLoginCredentialsByEmail;
				break;
			case VnativeProperty.AdminPortIdentity:
				value = SPFarm.Local.Services.GetValue<SPWebService>(SPConstants.AdminObjectName).WebApplications.GetValue<SPAdministrationWebApplication>().ApplicationPool.Username;
				break;
			case VnativeProperty.AdvertiseCobalt:
			{
				SPWebApplication sPWebApplication24 = null;
				if (SPFarm.Joined && id != Guid.Empty)
				{
					sPWebApplication24 = FindApplication(id);
				}
				if (sPWebApplication24 != null)
				{
					value = sPWebApplication24.CellStorageWebServiceEnabled;
				}
				else
				{
					value = true;
				}
				break;
			}
			case VnativeProperty.AdvertiseWssFeatures:
			{
				SPWebApplication sPWebApplication7 = null;
				SPIisSettings sPIisSettings = null;
				SPUrlZone zone2 = (SPUrlZone)arguments;
				if (SPFarm.Joined && id != Guid.Empty)
				{
					sPWebApplication7 = FindApplication(id);
				}
				if (sPWebApplication7 != null)
				{
					sPIisSettings = sPWebApplication7.GetIisSettingsWithFallback(zone2);
				}
				if (sPIisSettings != null)
				{
					value = sPIisSettings.EnableClientIntegration;
				}
				else
				{
					value = true;
				}
				break;
			}
			case VnativeProperty.AlertsEnabled:
				value = FindApplication(id).AlertsEnabled;
				break;
			case VnativeProperty.AlertTemplate:
			{
				SPWebApplication sPWebApplication13 = FindApplication(id);
				SPAlertTemplateCollection sPAlertTemplateCollection2 = new SPAlertTemplateCollection((SPWebService)sPWebApplication13.Parent);
				SPAlertTemplate sPAlertTemplate2 = sPAlertTemplateCollection2[(string)arguments];
				if (sPAlertTemplate2 == null)
				{
					sPAlertTemplate2 = sPAlertTemplateCollection2.DefaultTemplate;
				}
				value = ((sPAlertTemplate2 == null) ? null : sPAlertTemplate2.Xml);
				break;
			}
			case VnativeProperty.AlertTemplateId:
			{
				SPWebApplication sPWebApplication5 = FindApplication(id);
				SPAlertTemplateCollection sPAlertTemplateCollection = new SPAlertTemplateCollection((SPWebService)sPWebApplication5.Parent);
				SPAlertTemplate sPAlertTemplate = sPAlertTemplateCollection[(string)arguments];
				if (sPAlertTemplate == null)
				{
					sPAlertTemplate = sPAlertTemplateCollection.DefaultTemplate;
				}
				value = ((sPAlertTemplate == null) ? Guid.Empty : sPAlertTemplate.Id);
				break;
			}
			case VnativeProperty.AllowHighCharacterListFolderNames:
				value = false;
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication23 = FindApplication(id);
					if (sPWebApplication23 != null)
					{
						value = sPWebApplication23.AllowHighCharacterListFolderNames;
					}
				}
				break;
			case VnativeProperty.AlwaysProcessDocuments:
				value = FindApplication(id).AlwaysProcessDocuments;
				break;
			case VnativeProperty.UseClaimsAuthentication:
				value = FindApplication(id).UseClaimsAuthentication;
				break;
			case VnativeProperty.AlertsLimited:
				value = FindApplication(id).AlertsLimited;
				break;
			case VnativeProperty.AlertsMaximum:
				value = FindApplication(id).AlertsMaximum;
				break;
			case VnativeProperty.AlertsMaximumQuerySet:
				value = FindApplication(id).AlertsMaximumQuerySet;
				break;
			case VnativeProperty.AVAllowDownload:
				value = EffectiveAntivirusSettings.AllowDownload;
				break;
			case VnativeProperty.AVAllowQuarantinedFileDownload:
				value = EffectiveAntivirusSettings.AllowQuarantinedFileDownload;
				break;
			case VnativeProperty.AVCleaningEnabled:
				value = EffectiveAntivirusSettings.CleaningEnabled;
				break;
			case VnativeProperty.AVDownloadScanEnabled:
				value = EffectiveAntivirusSettings.DownloadScanEnabled;
				break;
			case VnativeProperty.AVNumberOfThreads:
				value = EffectiveAntivirusSettings.NumberOfThreads;
				break;
			case VnativeProperty.AVTimeout:
				value = (int)EffectiveAntivirusSettings.Timeout.TotalSeconds;
				break;
			case VnativeProperty.AVUploadScanEnabled:
				value = EffectiveAntivirusSettings.UploadScanEnabled;
				break;
			case VnativeProperty.AVVendorId:
				value = EffectiveAntivirusSettings.GetVendorId();
				break;
			case VnativeProperty.AVVendorUpdateCount:
				value = EffectiveAntivirusSettings.VendorUpdateCount;
				break;
			case VnativeProperty.AVSkipSearchCrawl:
				value = EffectiveAntivirusSettings.SkipSearchCrawl;
				break;
			case VnativeProperty.BlockedExtension:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				string extension3 = SPFileExtensionUtil.NormalizeFileType((string)arguments);
				SPWebApplication sPWebApplication17 = FindApplication(id);
				value = sPWebApplication17.InternalBlockedFileExtensions.ContainExtension(extension3);
				break;
			}
			case VnativeProperty.ViewAuditBlockedExtension:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				string extension2 = SPFileExtensionUtil.NormalizeFileType((string)arguments);
				SPWebApplication sPWebApplication16 = FindApplication(id);
				value = sPWebApplication16.InternalBlockedViewAuditFileExtensions.ContainExtension(extension2);
				break;
			}
			case VnativeProperty.ListViewAuditEnabled:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				SPWebApplication sPWebApplication12 = FindApplication(id);
				value = sPWebApplication12.ListViewAuditEnabled;
				break;
			}
			case VnativeProperty.ContentTypeRestricted:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				SPWebApplication sPWebApplication9 = FindApplication(id);
				string item = (string)arguments;
				ICollection<string> allowedInlineDownloadedMimeTypes = sPWebApplication9.AllowedInlineDownloadedMimeTypes;
				value = !allowedInlineDownloadedMimeTypes.Contains(item);
				break;
			}
			case VnativeProperty.CanaryEnabled:
				if (!SPFarm.Joined)
				{
					value = false;
				}
				else
				{
					value = FindApplication(id).FormDigestSettings.Enabled;
				}
				break;
			case VnativeProperty.CanaryExpires:
				value = FindApplication(id).FormDigestSettings.Expires;
				break;
			case VnativeProperty.CanaryTimeout:
				value = Convert.ToInt32(FindApplication(id).FormDigestSettings.Timeout.TotalMinutes);
				break;
			case VnativeProperty.RequireDynamicCanary:
			{
				SPUrlZone zone = (SPUrlZone)arguments;
				value = FindApplication(id).RequireDynamicCanary(zone);
				break;
			}
			case VnativeProperty.ChangeLogExpirationEnabled:
				value = FindApplication(id).ChangeLogExpirationEnabled;
				break;
			case VnativeProperty.ChangeLogRetentionPeriod:
				value = FindApplication(id).ChangeLogRetentionPeriod.Days;
				break;
			case VnativeProperty.ConnectionString:
			{
				string[] array3;
				if (id.Equals(Guid.Empty))
				{
					array3 = new string[5];
					SPConfigurationDatabase local2 = SPConfigurationDatabase.Local;
					array3[0] = SPSqlConnectionString.GetNormalizedDataSource(local2.Server.Name, local2.ServiceInstance.Name);
					array3[1] = local2.Name;
					array3[2] = local2.Username;
					array3[3] = local2.Password;
					array3[4] = local2.Id.ToString("B");
				}
				else
				{
					array3 = new string[4];
					SPContentDatabase sPContentDatabase2 = (SPContentDatabase)SPFarm.Local.GetObject(id);
					if (sPContentDatabase2 == null)
					{
						throw new ArgumentException();
					}
					array3[0] = SPSqlConnectionString.GetNormalizedDataSource(sPContentDatabase2.Server, sPContentDatabase2.ServiceInstance.Name);
					array3[1] = sPContentDatabase2.Name;
					array3[2] = sPContentDatabase2.Username;
					array3[3] = sPContentDatabase2.Password;
				}
				value = array3;
				break;
			}
			case VnativeProperty.DatabaseIds:
			{
				SPWebApplication sPWebApplication20 = SPFarm.Local.Services.GetValue<SPWebService>(SPConstants.DefaultLocalObjectName).WebApplications[id];
				if (sPWebApplication20 == null && SPAdministrationWebApplication.Local.Id.Equals(id))
				{
					sPWebApplication20 = SPAdministrationWebApplication.Local;
				}
				if (sPWebApplication20 == null)
				{
					throw new ArgumentException();
				}
				SPContentDatabaseCollection contentDatabases = sPWebApplication20.ContentDatabases;
				string[] array;
				if (contentDatabases.Count == 0)
				{
					array = new string[1] { Guid.Empty.ToString() };
				}
				else
				{
					array = new string[contentDatabases.Count];
					int num = 0;
					foreach (SPContentDatabase item2 in contentDatabases)
					{
						array[num++] = item2.Id.ToString();
					}
				}
				value = array;
				break;
			}
			case VnativeProperty.DeadWebAutoDelete:
				value = FindApplication(id).AutomaticallyDeleteUnusedSiteCollections;
				break;
			case VnativeProperty.DeadWebNotifyAfter:
				value = FindApplication(id).UnusedSiteNotificationPeriod.Days;
				break;
			case VnativeProperty.DeadWebNumNotifications:
				value = FindApplication(id).UnusedSiteNotificationsBeforeDeletion;
				break;
			case VnativeProperty.DeadWebSendEmail:
				value = FindApplication(id).SendUnusedSiteCollectionNotifications;
				break;
			case VnativeProperty.DefaultTimeZone:
				if (!SPFarm.Joined)
				{
					value = -1;
				}
				else
				{
					value = FindApplication(id).DefaultTimeZone;
				}
				break;
			case VnativeProperty.EventHandlersEnabled:
				value = FindApplication(id).EventHandlersEnabled;
				break;
			case VnativeProperty.EventLogRetentionPeriod:
				value = FindApplication(id).EventLogRetentionPeriod.Days;
				break;
			case VnativeProperty.FarmFeatureDefinitionsRevisionCount:
				if (SPFarm.Joined)
				{
					value = SPFarm.Local.FeatureDefinitionsRevisionCount;
				}
				else
				{
					value = -1;
				}
				break;
			case VnativeProperty.ForceseekEnabled:
				if (SPFarm.Joined)
				{
					value = FindApplication(id).ForceseekEnabled;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.FileNotFoundPage:
				value = FindApplication(id).FileNotFoundPage;
				break;
			case VnativeProperty.FullTextSearchEnabled:
				value = false;
				break;
			case VnativeProperty.HtmlTransOn:
				if (SPFarm.Joined)
				{
					value = SPWebService.ContentService.HtmlTransformSettings.Enabled;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.HtmlTransServerLocation:
				value = SPFarm.Local.Services.GetValue<SPWebService>().HtmlTransformSettings.ServerLocation;
				break;
			case VnativeProperty.HtmlTransMaximumCacheSize:
				value = SPFarm.Local.Services.GetValue<SPWebService>().HtmlTransformSettings.MaximumCacheSize;
				break;
			case VnativeProperty.HtmlTransMaximumFileSize:
				value = SPFarm.Local.Services.GetValue<SPWebService>().HtmlTransformSettings.MaximumFileSize;
				break;
			case VnativeProperty.HtmlTransTimeout:
				value = SPFarm.Local.Services.GetValue<SPWebService>().HtmlTransformSettings.Timeout.TotalSeconds;
				break;
			case VnativeProperty.MaximumFileSize:
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication11 = FindApplication(id);
					string text = (string)arguments;
					value = sPWebApplication11.GetMaxFileSizeForExtensionInBytes((text == null) ? null : Microsoft.SharePoint.Utilities.SPUtility.GetUrlLeafExtension(text));
				}
				else
				{
					value = 2146435072L;
				}
				break;
			case VnativeProperty.MaxListItemRowOrdinal:
				value = 1;
				break;
			case VnativeProperty.MaxResultSetOverride:
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication10 = FindApplication(id);
					value = sPWebApplication10.MaxItemsPerThrottledOperationOverride;
				}
				else
				{
					value = 20000;
				}
				break;
			case VnativeProperty.MaxResultSetOverrideAllowed:
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication8 = FindApplication(id);
					value = sPWebApplication8.AllowOMCodeOverrideThrottleSettings;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.MaxTemplateDocumentSize:
				value = SPFarm.Local.Services.GetValue<SPWebService>().MaxTemplateDocumentSize;
				break;
			case VnativeProperty.NewIndicatorCutOff:
			{
				SPWebApplication sPWebApplication6 = FindApplication(id);
				value = sPWebApplication6.DaysToShowNewIndicator;
				break;
			}
			case VnativeProperty.OfficialFileName:
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication4 = FindApplication(id);
					value = sPWebApplication4.OfficialFileName;
				}
				else
				{
					value = null;
				}
				break;
			case VnativeProperty.OutgoingMailSettings:
			{
				SPWebApplication sPWebApplication = FindApplication(id);
				if (sPWebApplication != null)
				{
					SPOutboundMailServiceInstance outboundMailServiceInstance = sPWebApplication.OutboundMailServiceInstance;
					if (outboundMailServiceInstance != null)
					{
						bool flag = SPMailMessageHelper.IsManagedSmtpClientRequired(sPWebApplication.Farm);
						value = new string[5]
						{
							outboundMailServiceInstance.Server.Address,
							sPWebApplication.OutboundMailSenderAddress,
							sPWebApplication.OutboundMailReplyToAddress,
							sPWebApplication.OutboundMailCodePage.ToString(NumberFormatInfo.InvariantInfo),
							flag.ToString()
						};
					}
					else
					{
						value = new string[5]
						{
							string.Empty,
							string.Empty,
							string.Empty,
							string.Empty,
							string.Empty
						};
					}
				}
				break;
			}
			case VnativeProperty.PluggableParserClassId:
			{
				SPWebService value4 = SPFarm.Local.Services.GetValue<SPWebService>();
				SPDocumentParser value5 = null;
				value4.PluggableParsers.TryGetValue((string)arguments, out value5);
				if (value5 != null)
				{
					value = value5.ClassId;
				}
				else
				{
					value = Guid.Empty;
				}
				break;
			}
			case VnativeProperty.PluggableParserProgId:
			{
				SPWebService value2 = SPFarm.Local.Services.GetValue<SPWebService>();
				SPDocumentParser value3 = null;
				value2.PluggableParsers.TryGetValue((string)arguments, out value3);
				if (value3 != null)
				{
					value = value3.ProgId;
				}
				else
				{
					value = string.Empty;
				}
				break;
			}
			case VnativeProperty.PresenceEnabled:
			{
				SPWebApplication sPWebApplication25 = FindApplication(id);
				value = sPWebApplication25.PresenceEnabled;
				break;
			}
			case VnativeProperty.VssIsEnabled:
			{
				SPWriterServiceInstance local6 = SPWriterServiceInstance.Local;
				value = false;
				if (local6 != null)
				{
					value = local6.IsEnabled();
				}
				break;
			}
			case VnativeProperty.VssOnIdentifyInfo:
			{
				SPWriterServiceInstance local5 = SPWriterServiceInstance.Local;
				value = null;
				if (local5 != null)
				{
					value = SPWriterServiceInstance.OnIdentify();
				}
				break;
			}
			case VnativeProperty.VssOnPreBackupInfo:
			{
				SPWriterServiceInstance local4 = SPWriterServiceInstance.Local;
				value = null;
				if (local4 != null)
				{
					value = SPWriterServiceInstance.OnPreBackup((object[,])arguments);
				}
				break;
			}
			case VnativeProperty.VssOnPostRestoreInfo:
			{
				SPWriterServiceInstance local3 = SPWriterServiceInstance.Local;
				value = null;
				if (local3 != null)
				{
					value = SPWriterServiceInstance.OnPostRestore((object[,])arguments, bForceReattachDb: false);
				}
				break;
			}
			case VnativeProperty.SecurityPolicy:
				if (SPFarm.Joined)
				{
					SPWebApplication sPWebApplication22 = FindApplication(id);
					SPUrlZone zone4 = (SPUrlZone)arguments;
					value = sPWebApplication22.ZonePolicies(zone4).PolicyCache;
				}
				else
				{
					value = SPPolicyCollection.NullPolicyCache;
				}
				break;
			case VnativeProperty.RecycleBinCleanupEnabled:
				value = FindApplication(id).RecycleBinCleanupEnabled;
				break;
			case VnativeProperty.RecycleBinEnabled:
				value = FindApplication(id).RecycleBinEnabled;
				break;
			case VnativeProperty.RecycleBinRetentionPeriod:
				value = FindApplication(id).RecycleBinRetentionPeriod;
				break;
			case VnativeProperty.SecondStageRecycleBinQuota:
				value = FindApplication(id).SecondStageRecycleBinQuota;
				break;
			case VnativeProperty.SiteUrl:
			{
				SPSite sPSite = new SPSite(id, new SPUserToken(null));
				value = sPSite.Url;
				break;
			}
			case VnativeProperty.SMTPServer:
			{
				SPOutboundMailServiceInstance outboundMailServiceInstance2 = FindApplication(id).OutboundMailServiceInstance;
				if (outboundMailServiceInstance2 != null)
				{
					value = outboundMailServiceInstance2.Server.Address;
				}
				else
				{
					value = string.Empty;
				}
				break;
			}
			case VnativeProperty.StrictBrowserFileHandling:
			{
				SPWebApplication sPWebApplication21 = FindApplication(id);
				value = sPWebApplication21.BrowserFileHandling == SPBrowserFileHandling.Strict;
				break;
			}
			case VnativeProperty.SyndicationEnabled:
				value = FindApplication(id).SyndicationEnabled;
				break;
			case VnativeProperty.TemplateID:
			{
				byte[] array2 = id.ToByteArray();
				int num2 = Convert.ToInt32(array2[0]) + Convert.ToInt32(array2[1]) * 256;
				SPWebService contentService = SPWebService.ContentService;
				if (contentService == null)
				{
					throw new SPException(SPResource.GetString("DoesNotSupportWebTemplate"));
				}
				{
					foreach (SPPersistedCustomWebTemplate galleryCustomTemplate in contentService.GalleryCustomTemplates)
					{
						if (galleryCustomTemplate.GlobalId == num2)
						{
							value = galleryCustomTemplate.TemplateImage.Id;
							break;
						}
					}
					break;
				}
			}
			case VnativeProperty.TimerInternalJobs:
			{
				SPTimerService timerService = SPFarm.Local.TimerService;
				value = new string[2]
				{
					timerService.SweepSchedule.ToString(),
					timerService.LockRefreshSchedule.ToString()
				};
				break;
			}
			case VnativeProperty.TimerLockTimeout:
				value = SPFarm.Local.TimerService.LockTimeout;
				break;
			case VnativeProperty.UseDirectoryManagementService:
				if (SPFarm.Joined)
				{
					SPIncomingEmailService value7 = SPFarm.Local.Services.GetValue<SPIncomingEmailService>();
					value = value7.Enabled && value7.UseDirectoryManagementService;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.IncomingEmailServiceServerAddress:
				if (SPFarm.Joined)
				{
					SPIncomingEmailService value6 = SPFarm.Local.Services.GetValue<SPIncomingEmailService>();
					if (value6.Enabled && value6.UseDirectoryManagementService)
					{
						value = value6.ServerDisplayAddress;
					}
					else
					{
						value = "";
					}
				}
				else
				{
					value = "";
				}
				break;
			case VnativeProperty.ExtensionIsWebFile:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				string extension4 = SPFileExtensionUtil.NormalizeFileType((string)arguments);
				SPWebApplication sPWebApplication19 = FindApplication(id);
				value = sPWebApplication19.InternalWebFileExtensions.ContainExtension(extension4);
				break;
			}
			case VnativeProperty.WildcardInclusions:
			{
				SPWebApplication sPWebApplication18 = FindApplication(id);
				List<string> list3 = new List<string>();
				foreach (SPPrefix prefix in sPWebApplication18.Prefixes)
				{
					if (prefix.PrefixType == SPPrefixType.WildcardInclusion)
					{
						list3.Add(prefix.Name);
					}
				}
				value = list3.ToArray();
				break;
			}
			case VnativeProperty.HostHeaderWildcardInclusions:
			{
				List<string> list2 = new List<string>();
				foreach (SPPrefix hostHeaderPrefix in SPWebService.ContentService.HostHeaderPrefixes)
				{
					if (hostHeaderPrefix.PrefixType == SPPrefixType.WildcardInclusion)
					{
						list2.Add(hostHeaderPrefix.Name);
					}
				}
				value = list2.ToArray();
				break;
			}
			case VnativeProperty.IrmRMSEnabled:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmRMSEnabled;
				break;
			case VnativeProperty.IrmAddinsEnabled:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmAddinsEnabled;
				break;
			case VnativeProperty.IrmRMSUseAD:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmRMSUseAD;
				break;
			case VnativeProperty.IrmRMSCertServer:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmRMSCertServer;
				break;
			case VnativeProperty.IrmChanges:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmChanges;
				break;
			case VnativeProperty.IrmSubscriptionScopeSettingsEnabled:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmSubscriptionScopeSettingsEnabled;
				break;
			case VnativeProperty.IrmServiceAuthenticationCertificateName:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmServiceAuthenticationCertificateName;
				break;
			case VnativeProperty.IrmUseOauth:
				value = SPFarm.Local.Services.GetValue<SPWebService>().IrmSettings.IrmUseOauth;
				break;
			case VnativeProperty.LargeFileChunkSize:
				if (SPFarm.Joined)
				{
					value = SPWebService.ContentService.LargeFileChunkSize;
				}
				else
				{
					value = 5209920;
				}
				break;
			case VnativeProperty.FileReadChunkSize:
				if (SPFarm.Joined)
				{
					value = SPWebService.ContentService.FileReadChunkSize;
				}
				else
				{
					value = 64320;
				}
				break;
			case VnativeProperty.TokenTimeout:
				if (SPFarm.Joined)
				{
					value = Convert.ToInt32(SPWebService.ContentService.TokenTimeout.TotalMinutes);
				}
				else
				{
					value = 1440;
				}
				break;
			case VnativeProperty.DynamicClaimCacheTimeout:
				if (SPFarm.Joined)
				{
					value = Convert.ToInt32(SPWebService.ContentService.DynamicClaimCacheTimeout.TotalMinutes);
				}
				else
				{
					value = 5;
				}
				break;
			case VnativeProperty.CommandTimeout:
				if (SPFarm.Joined)
				{
					value = SPFarm.Local.Services.GetValue<SPDatabaseService>().CommandTimeout;
				}
				else
				{
					value = 0;
				}
				break;
			case VnativeProperty.MaxItemsPerThrottledOperation:
				value = FindApplication(id).MaxItemsPerThrottledOperation;
				break;
			case VnativeProperty.CascadeDeleteTimeoutMultiplier:
				value = FindApplication(id).CascadeDeleteTimeoutMultiplier;
				break;
			case VnativeProperty.CascadeDeleteMaximumItemLimit:
				value = FindApplication(id).CascadeDeleteMaximumItemLimit;
				break;
			case VnativeProperty.VhresultEnabled:
				if (SPFarm.Joined && SPWebService.ContentService != null)
				{
					value = SPWebService.ContentService.VhresultEnabled;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.RefCountTrackingEnabled:
				if (SPFarm.Joined && SPWebService.ContentService != null)
				{
					value = SPWebService.ContentService.RefCountTrackingEnabled;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.RefCountCallStackTrackingEnabled:
				if (SPFarm.Joined && SPWebService.ContentService != null)
				{
					value = SPWebService.ContentService.RefCountCallStackTrackingEnabled;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.RefCountTrackingAutoReleaseEnabled:
				if (SPFarm.Joined && SPWebService.ContentService != null)
				{
					value = SPWebService.ContentService.RefCountTrackingAutoReleaseEnabled;
				}
				else
				{
					value = false;
				}
				break;
			case VnativeProperty.RefCountTrackingMaxCallStacks:
				if (SPFarm.Joined && SPWebService.ContentService != null)
				{
					value = SPWebService.ContentService.RefCountTrackingMaxCallStacks;
				}
				else
				{
					value = 32;
				}
				break;
			case VnativeProperty.RequestGuidForCurrentThread:
			{
				SPMonitoredScope current = SPMonitoredScope.Current;
				if (current != null)
				{
					value = current.Id;
				}
				else
				{
					value = Guid.Empty;
				}
				break;
			}
			case VnativeProperty.SMTPTimeout:
				if (SPFarm.Joined && SPWebService.ContentService != null)
				{
					value = Convert.ToInt32(SPWebService.ContentService.SMTPTimeout.TotalSeconds);
				}
				else
				{
					value = 90;
				}
				break;
			case VnativeProperty.ExternalUrlZone:
			{
				SPWebApplication sPWebApplication3 = FindApplication(id);
				if (sPWebApplication3.ExternalUrlZone.HasValue)
				{
					value = sPWebApplication3.ExternalUrlZone;
				}
				else
				{
					value = SPUrlZone.Default;
				}
				break;
			}
			case VnativeProperty.UseExternalUrlZoneForAlerts:
			{
				SPWebApplication sPWebApplication2 = FindApplication(id);
				value = sPWebApplication2.UseExternalUrlZoneForAlerts;
				break;
			}
			case VnativeProperty.IsReadOnly:
			{
				if (id.Equals(Guid.Empty))
				{
					SPConfigurationDatabase local = SPConfigurationDatabase.Local;
					value = local.IsReadOnly;
					break;
				}
				SPDatabase sPDatabase = (SPDatabase)SPFarm.Local.GetObject(id);
				if (sPDatabase == null)
				{
					throw new ArgumentException();
				}
				value = sPDatabase.IsReadOnly;
				break;
			}
			case VnativeProperty.FileSavePostProcessExtensions:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				string extension = SPFileExtensionUtil.NormalizeFileType((string)arguments);
				SPWebApplication webapp = FindApplication(id);
				value = SPFilePostProcessorJob.CanExtensionBePostProcessed(webapp, extension);
				break;
			}
			case VnativeProperty.SupportsStoredProceduresSchemaVersion:
			{
				if (!SPFarm.Joined)
				{
					value = false;
					break;
				}
				SPContentDatabase sPContentDatabase = (SPContentDatabase)SPFarm.Local.GetObject(id);
				if (sPContentDatabase == null)
				{
					throw new ArgumentException();
				}
				string version = (string)arguments;
				value = sPContentDatabase.StoredProceduresSchemaVersion >= new Version(version);
				break;
			}
			default:
				throw new ArgumentException();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946108788u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The following error occured while trying to read the {0} property.  {1}", ((VnativeProperty)key).ToString(), ex.Message);
			throw;
		}
	}

	public void LookupSite(string requestUrl, bool swapSchemesForPathBasedSites, int iisInstanceId, ref int zone, ref Guid siteId, out string siteServerRelativeUrl, out string siteFullUrl, out Guid appId, out Guid databaseId, out Guid siteSubscriptionId, out string databaseServer, out string databaseName, out string databaseUsername, out string databasePassword, out int databaseVersionMajor, out int databaseVersionMinor, out int databaseVersionBuild, out int databaseVersionRevision, out int sprocsVersionMajor, out int sprocsVersionMinor, out int sprocsVersionBuild, out int sprocsVersionRevision, out bool useHostHeaderForSiteName, out bool hostHeaderSiteSchemeIsHttps, out bool incompatibleDatabaseVersion, out bool lookupRequiredContext, out bool appWebRequest, out string appHostHeaderRedirectDomain, out string appDomain, out string requestAppWebDomainId, out string appSiteDomainPrefix)
	{
		requestAppWebDomainId = null;
		if (iisInstanceId != -1)
		{
			SPThreadContext.Items["INSTANCE_ID"] = iisInstanceId;
		}
		SPSite sPSite = ((!string.IsNullOrEmpty(requestUrl)) ? new SPSite(SPFarm.Local, new Uri(requestUrl), contextSite: true, swapSchemesForPathBasedSites, new SPUserToken(null)) : new SPSite(siteId, (SPUrlZone)zone));
		using (sPSite)
		{
			if (iisInstanceId != -1)
			{
				SPThreadContext.Items.Remove("INSTANCE_ID");
			}
			GetSiteProperties(sPSite, out siteServerRelativeUrl, out siteFullUrl, out zone, out appId, out siteId, out databaseId, out siteSubscriptionId, out databaseServer, out databaseName, out databaseUsername, out databasePassword, out databaseVersionMajor, out databaseVersionMinor, out databaseVersionBuild, out databaseVersionRevision, out sprocsVersionMajor, out sprocsVersionMinor, out sprocsVersionBuild, out sprocsVersionRevision, out useHostHeaderForSiteName, out hostHeaderSiteSchemeIsHttps, out incompatibleDatabaseVersion, out lookupRequiredContext, out appWebRequest, out appHostHeaderRedirectDomain, out appDomain, out appSiteDomainPrefix);
		}
		if (!string.IsNullOrEmpty(requestUrl))
		{
			Microsoft.SharePoint.Utilities.SPUtility.IsAppWebUrl3(new Uri(requestUrl), ref requestAppWebDomainId);
		}
		else
		{
			Microsoft.SharePoint.Utilities.SPUtility.IsAppWebUrl3(new Uri(siteFullUrl), ref requestAppWebDomainId);
		}
	}

	private void GetSiteProperties(SPSite site, out string siteServerRelativeUrl, out string siteFullUrl, out int zone, out Guid appId, out Guid siteId, out Guid databaseId, out Guid siteSubscriptionId, out string databaseServer, out string databaseName, out string databaseUsername, out string databasePassword, out int databaseVersionMajor, out int databaseVersionMinor, out int databaseVersionBuild, out int databaseVersionRevision, out int sprocsVersionMajor, out int sprocsVersionMinor, out int sprocsVersionBuild, out int sprocsVersionRevision, out bool useHostHeaderForSiteName, out bool hostHeaderSiteSchemeIsHttps, out bool incompatibleDatabaseVersion, out bool lookupRequiredContext, out bool appWebRequest, out string strAppHostHeaderRedirectDomain, out string appDomain, out string appSiteDomainPrefix)
	{
		incompatibleDatabaseVersion = false;
		useHostHeaderForSiteName = site.HostHeaderIsSiteName;
		siteServerRelativeUrl = site.ServerRelativeUrl;
		zone = (int)site.Zone;
		appId = site.WebApplication.Id;
		siteId = site.ID;
		SPContentDatabase contentDatabase = site.ContentDatabase;
		lookupRequiredContext = site.m_LookupRequiredContext;
		appWebRequest = site.AppWebRequest;
		appSiteDomainPrefix = site.AppSiteDomainPrefix;
		strAppHostHeaderRedirectDomain = site.AppHostHeaderRedirectDomain;
		siteSubscriptionId = ((site.SiteSubscription != null) ? site.SiteSubscription.Id.Id : Guid.Empty);
		if (useHostHeaderForSiteName)
		{
			SPHostHeaderSiteUriScheme sPHostHeaderSiteUriScheme = SPHostHeaderSiteUri.SchemeFromUri(new Uri(site.Url));
			hostHeaderSiteSchemeIsHttps = SPHostHeaderSiteUriScheme.Https == sPHostHeaderSiteUriScheme;
		}
		else
		{
			hostHeaderSiteSchemeIsHttps = false;
		}
		siteFullUrl = site.Url;
		databaseId = contentDatabase.Id;
		try
		{
			contentDatabase.ValidateBackwardsCompatibility();
		}
		catch (SPUpgradeException)
		{
			incompatibleDatabaseVersion = true;
		}
		databaseServer = SPSqlConnectionString.GetNormalizedDataSource(contentDatabase.Server, contentDatabase.ServiceInstance.Name);
		databaseName = contentDatabase.Name;
		databaseUsername = contentDatabase.Username;
		databasePassword = contentDatabase.Password;
		Version schemaVersion = contentDatabase.SchemaVersion;
		databaseVersionMajor = ((!(schemaVersion == null)) ? schemaVersion.Major : 0);
		databaseVersionMinor = ((!(schemaVersion == null)) ? schemaVersion.Minor : 0);
		databaseVersionBuild = ((!(schemaVersion == null)) ? schemaVersion.Build : 0);
		databaseVersionRevision = ((!(schemaVersion == null)) ? schemaVersion.Revision : 0);
		Version storedProceduresSchemaVersion = contentDatabase.StoredProceduresSchemaVersion;
		sprocsVersionMajor = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Major : 0);
		sprocsVersionMinor = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Minor : 0);
		sprocsVersionBuild = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Build : 0);
		sprocsVersionRevision = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Revision : 0);
		appDomain = string.Empty;
		if (SPWebService.ContentService != null && !SPWebService.ContentService.SupportMultipleAppDomains)
		{
			AppManagementService local = AppManagementService.Local;
			if (null != local && !string.IsNullOrEmpty(local.AppDomain))
			{
				appDomain = local.AppDomain;
			}
		}
		else
		{
			appDomain = site.WebApplication.AppDomains.GetAppDomain(site.Zone);
		}
	}

	public void GetCommonApplicationProperties(Guid applicationId, int currentZone, out bool recycleBinEnabled, out int newIndicatorCutOff, out bool presenceEnabled, out bool syndicationEnabled, out bool multipleAppDomainsEnabled, out object securityPolicyCache, out object zoneUrls, out object appDomains, out object officialFileNames, out int queryResultMax, out int listscopesMax, out int queryLookupFieldsMax, out bool clientObjectModelRequiresUseRemoteAPIsPermission)
	{
		try
		{
			List<string> list = new List<string>();
			List<string> list2 = new List<string>();
			List<string> list3 = new List<string>();
			multipleAppDomainsEnabled = SPWebService.ContentService != null && SPWebService.ContentService.SupportMultipleAppDomains;
			if (SPFarm.Joined)
			{
				SPWebApplication sPWebApplication = FindApplication(applicationId);
				recycleBinEnabled = sPWebApplication.RecycleBinEnabled;
				newIndicatorCutOff = sPWebApplication.DaysToShowNewIndicator;
				presenceEnabled = sPWebApplication.PresenceEnabled;
				syndicationEnabled = sPWebApplication.SyndicationEnabled;
				securityPolicyCache = sPWebApplication.ZonePolicies((SPUrlZone)currentZone).PolicyCache;
				foreach (SPUrlZone value in Enum.GetValues(typeof(SPUrlZone)))
				{
					list.Add(sPWebApplication.GetResponseUri(value).OriginalString);
				}
				if (multipleAppDomainsEnabled)
				{
					foreach (SPUrlZone value2 in Enum.GetValues(typeof(SPUrlZone)))
					{
						list2.Add(sPWebApplication.AppDomains.GetAppDomain(value2));
					}
				}
				if (HttpContext.Current != null)
				{
					int num = 0;
					SPOfficialFileHost sPOfficialFileHost = null;
					for (num = 0; num < sPWebApplication.OfficialFileHosts.Count; num++)
					{
						sPOfficialFileHost = sPWebApplication.OfficialFileHosts[num];
						if (sPOfficialFileHost.ShowOnSendToMenu)
						{
							string text = sPOfficialFileHost.UniqueId.ToString();
							string text2 = OfficialFile.OfficialFileActionAsString[(int)sPOfficialFileHost.Action];
							string text3 = sPOfficialFileHost.OfficialFileName.Replace(AttributeListSecondaryEncodedDelimiter, AttributeListSecondaryEncodedDelimiterEncoded);
							string text4 = text3.Replace(AttributeListDelimiter, AttributeListDelimiterEncoded);
							list3.Add(string.Concat(text4, AttributeListDelimiter + text, AttributeListDelimiter + text2));
						}
					}
				}
				queryResultMax = (int)sPWebApplication.MaxItemsPerThrottledOperation;
				listscopesMax = (int)sPWebApplication.MaxUniquePermScopesPerList;
				queryLookupFieldsMax = (int)sPWebApplication.MaxQueryLookupFields;
				SPIisSettings iisSettingsWithFallback = sPWebApplication.GetIisSettingsWithFallback((SPUrlZone)currentZone);
				if (iisSettingsWithFallback == null)
				{
					clientObjectModelRequiresUseRemoteAPIsPermission = true;
				}
				else
				{
					clientObjectModelRequiresUseRemoteAPIsPermission = iisSettingsWithFallback.ClientObjectModelRequiresUseRemoteAPIsPermission;
				}
			}
			else
			{
				recycleBinEnabled = true;
				newIndicatorCutOff = 2;
				presenceEnabled = true;
				syndicationEnabled = false;
				securityPolicyCache = SPPolicyCollection.NullPolicyCache;
				queryResultMax = 5000;
				listscopesMax = 50000;
				queryLookupFieldsMax = 12;
				clientObjectModelRequiresUseRemoteAPIsPermission = true;
			}
			zoneUrls = list.ToArray();
			appDomains = list2.ToArray();
			officialFileNames = list3.ToArray();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946824802u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The following error occured while trying to read the common properties of the application with id: {0}:  {1}", applicationId.ToString(), ex.ToString());
			throw;
		}
	}

	public void GetCommonServiceProperties(out int largeFileChunkSize, out int fileReadChunkSize, out int AVVendorId, out bool htmlTransOn, out int TokenTimeoutMinutes, out int dynamicClaimCacheTimeoutInMinutes, out int connectionTimeout, out int commandTimeout, out int membershipUserKeyType, out bool vhresultEnabled, out bool refCountTrackingEnabled, out bool refCountCallStackTrackingEnabled, out bool refCountTrackingAutoReleaseEnabled, out int refCountTrackingMaxCallStacks, out bool fScopeEveryoneToSiteCollectionOnly, out object serverDebugFlags)
	{
		try
		{
			SPWebService sPWebService = (SPFarm.Joined ? SPWebService.ContentService : null);
			if (sPWebService != null)
			{
				largeFileChunkSize = sPWebService.LargeFileChunkSize;
				fileReadChunkSize = sPWebService.FileReadChunkSize;
				AVVendorId = sPWebService.AntivirusSettings.GetVendorId();
				htmlTransOn = sPWebService.HtmlTransformSettings.Enabled;
				TokenTimeoutMinutes = Convert.ToInt32(sPWebService.TokenTimeout.TotalMinutes);
				dynamicClaimCacheTimeoutInMinutes = Convert.ToInt32(sPWebService.DynamicClaimCacheTimeout.TotalMinutes);
				connectionTimeout = SPFarm.Local.Services.GetValue<SPDatabaseService>().ConnectionTimeout;
				commandTimeout = SPFarm.Local.Services.GetValue<SPDatabaseService>().CommandTimeout;
				membershipUserKeyType = 1;
				vhresultEnabled = sPWebService.VhresultEnabled;
				refCountTrackingEnabled = sPWebService.RefCountTrackingEnabled;
				refCountCallStackTrackingEnabled = sPWebService.RefCountCallStackTrackingEnabled;
				refCountTrackingAutoReleaseEnabled = sPWebService.RefCountTrackingAutoReleaseEnabled;
				refCountTrackingMaxCallStacks = sPWebService.RefCountTrackingMaxCallStacks;
				fScopeEveryoneToSiteCollectionOnly = sPWebService.ScopeEveryoneToSiteCollectionOnly;
				List<int> list = new List<int>(SPFarm.Local.ServerDebugFlags);
				serverDebugFlags = list.ToArray();
			}
			else
			{
				largeFileChunkSize = 5209920;
				fileReadChunkSize = 64320;
				AVVendorId = 0;
				htmlTransOn = false;
				TokenTimeoutMinutes = 1440;
				dynamicClaimCacheTimeoutInMinutes = 5;
				connectionTimeout = 15;
				commandTimeout = 0;
				membershipUserKeyType = 0;
				vhresultEnabled = false;
				refCountTrackingEnabled = false;
				refCountCallStackTrackingEnabled = false;
				refCountTrackingAutoReleaseEnabled = false;
				refCountTrackingMaxCallStacks = 32;
				fScopeEveryoneToSiteCollectionOnly = false;
				serverDebugFlags = new int[0];
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946824803u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The following error occured while trying to read the common farm configuration properties: {0}", ex.ToString());
			throw;
		}
	}

	public void InitializeTimer(out long cacheVersion, out object jobDefinitions, out int timerMode, out Guid serverId, out bool isServerBusy)
	{
		try
		{
			SPTimerStore.InitializeTimer(out cacheVersion, out jobDefinitions, out timerMode, out serverId, out isServerBusy);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082672u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Monitorable, "The following error occured while trying to initialize the timer: {0}", ex.ToString());
			throw;
		}
	}

	public void CheckUpgradeMode(out bool isUpgradeMode)
	{
		try
		{
			SPTimerStore.CheckUpgradeMode(out isUpgradeMode);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082673u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Monitorable, "The following error occured while the timer service retrieved the current upgrade mode: {0}", ex.ToString());
			throw;
		}
	}

	public void CleanupNonRecurringJob(Guid jobDefinitionId)
	{
		try
		{
			SPTimerStore.CleanupNonRecurringJob(jobDefinitionId);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082864u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.High, "An error occured while the timer cleaned up following a one-time job. JobId: {0}, Error: {1}", jobDefinitionId.ToString(), ex.ToString());
			throw;
		}
	}

	public void CompleteRunningJob(Guid serviceId, Guid webApplicationId, Guid jobDefinitionId, int jobResult)
	{
		try
		{
			SPTimerStore.CompleteRunningJob(serviceId, webApplicationId, jobDefinitionId, jobResult);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082865u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.High, "An error occured while trying to complete a running timer job. JobId {0}, Error: {1}", jobDefinitionId.ToString(), ex.ToString());
			throw;
		}
	}

	public void PauseJobs()
	{
		try
		{
			SPJobStateManager.PauseAllJobs();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082866u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.High, "The following error occured while trying to pause all the pausable timer jobs: {0}", ex.ToString());
			throw;
		}
	}

	public void ResumeJobs()
	{
		try
		{
			SPJobStateManager.AllowResumeAllJobs();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082867u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.High, "The following error occured while trying to resume all the pausable timer jobs: {0}", ex.ToString());
			throw;
		}
	}

	public void OnTimerShutdown()
	{
		try
		{
			SPTimerStore.OnShutdown();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(846082868u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Monitorable, "The following error occured while trying to shutdown the timer service: {0}", ex.ToString());
			throw;
		}
	}

	public void GetLockedDatabaseIds(Guid webApplicationId, out object databaseIds)
	{
		try
		{
			databaseIds = SPContentDatabaseLockManager.GetLockedDatabaseIds(webApplicationId);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(963016502u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Monitorable, "The following error occured while trying to retrieve the locks owned by the local server: {0}", ex.ToString());
			throw;
		}
	}

	public void DeleteSite(Guid id, Guid databaseId, bool bRestorable)
	{
		if (SPFarm.Joined)
		{
			if (bRestorable)
			{
				SPConfigurationDatabase.Local.RecycleSite(id, databaseId);
			}
			else
			{
				SPConfigurationDatabase.Local.RemoveSite(id, databaseId);
			}
		}
	}

	public void InvalidateSiteCache(string requestUri, Guid siteId, out bool cacheWasInvalidated)
	{
		cacheWasInvalidated = SPSite.InvalidateCacheEntry(new Uri(requestUri), siteId);
	}

	private SPWebApplication FindApplication(Guid id)
	{
		SPConfigurationDatabase local = SPConfigurationDatabase.Local;
		if (local == null)
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", id.ToString(string.Empty, CultureInfo.InvariantCulture)));
		}
		SPPersistedObject sPPersistedObject = local.GetObject(id);
		if (sPPersistedObject == null)
		{
			throw new FileNotFoundException(SPResource.GetString("WebApplicationLookupFailed", id.ToString(string.Empty, CultureInfo.InvariantCulture)));
		}
		return (SPWebApplication)sPPersistedObject;
	}

	public void InvalidateNativeConfigurationProviderAppDomain()
	{
		SPConfigurationDatabase local = SPConfigurationDatabase.Local;
		AppDomain currentDomain = AppDomain.CurrentDomain;
		if (local != null && local.HasObjectCacheWatcherForAppDomain(currentDomain.Id))
		{
			ULS.SendTraceTag(7685253u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Skipping invalidation of all content SPWebService and SPWebApplication objects from native code since there is an object cache watcher for the current app domain.  Current AppDomain: {0} {1}:", currentDomain.FriendlyName, currentDomain.Id);
			return;
		}
		ULS.SendTraceTag(6678087u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Invalidating all content SPWebService and SPWebApplication objects from native code.  Current AppDomain: {0} {1}:", currentDomain.FriendlyName, currentDomain.Id);
		SPWebService sPWebService = SPWebService.ContentService;
		SPFarm sPFarm = null;
		if (sPWebService != null)
		{
			sPFarm = sPWebService.Farm;
			Guid id = sPWebService.Id;
			sPWebService.Uncache();
			if (sPFarm != null)
			{
				ULS.SendTraceTag(7685254u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Refreshing SPWebService.ContentService object for native code.");
				sPWebService = ((SPWebService)sPFarm.GetObject(id)) ?? sPWebService;
				ULS.SendTraceTag(7685255u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Refreshed SPWebService.ContentService object for native code.");
			}
			else
			{
				ULS.SendTraceTag(7685256u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Monitorable, "Could not refresh SPWebService.ContentService for native code because the SPFarm was null.");
			}
			ULS.SendTraceTag(7685257u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Refreshing all SPWebApplication objects for native code.");
			foreach (SPWebApplication webApplication in sPWebService.WebApplications)
			{
				if (webApplication != null)
				{
					ULS.SendTraceTag(7685258u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Refreshing SPWebApplication [{0}] for native code.", webApplication);
					sPFarm = webApplication.Farm;
					_ = webApplication.Id;
					webApplication.Uncache();
					if (sPFarm != null)
					{
						sPFarm.GetObject(webApplication.Id);
					}
					else
					{
						ULS.SendTraceTag(7685259u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Monitorable, "Could not refresh SPWebApplication for native code because the SPFarm was null.");
					}
					ULS.SendTraceTag(7685260u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Refreshed SPWebApplication [{0}] for native code.", webApplication);
				}
				else
				{
					ULS.SendTraceTag(7685261u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Monitorable, "Could not refresh SPWebApplication for native code because the SPWebApplication was null.");
				}
			}
			ULS.SendTraceTag(7685262u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "Refreshed all SPWebApplication objects for native code.");
		}
		else
		{
			ULS.SendTraceTag(7685263u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Monitorable, "Could not refresh objects for native code because the SPWebService was null.");
		}
	}
}
