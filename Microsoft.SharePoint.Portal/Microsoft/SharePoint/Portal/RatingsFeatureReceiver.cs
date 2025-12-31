using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class RatingsFeatureReceiver : SPFeatureReceiver
{
	private const string RatingsScalePropertyName = "Ratings_Scale";

	private const string RatingsFilledIconUrlPropertyName = "Ratings_FilledIconUrl";

	private const string RatingsHalfIconUrlPropertyName = "Ratings_HalfIconUrl";

	private SPLog m_log;

	private SPLog Log
	{
		get
		{
			if (m_log == null)
			{
				m_log = SPLog.GetInstance(GetType());
			}
			return m_log;
		}
	}

	public override void FeatureInstalled(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureUninstalling(SPFeatureReceiverProperties properties)
	{
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		SPSite sPSite = (SPSite)properties.Feature.Parent;
		if (sPSite.CompatibilityLevel < 15)
		{
			SPWeb rootWeb = sPSite.RootWeb;
			bool allowUnsafeUpdates = rootWeb.AllowUnsafeUpdates;
			try
			{
				rootWeb.AllowUnsafeUpdates = true;
				rootWeb.Properties["Ratings_ImageStripUrl"] = "/_layouts/Images/Ratings.png";
				rootWeb.Properties["Ratings_ImageStripRtlUrl"] = "/_layouts/Images/Ratingsrtl.png";
				rootWeb.Properties["Ratings_EmptyIconUrl"] = "/_layouts/Images/RatingsEmpty.png";
				rootWeb.Properties["Ratings_NewRatingIconUrl"] = "/_layouts/Images/RatingsNew.png";
				rootWeb.Properties["Ratings_FeatureActivated"] = "true";
				rootWeb.Properties.Update();
			}
			finally
			{
				rootWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		SPSite sPSite = (SPSite)properties.Feature.Parent;
		if (sPSite.CompatibilityLevel < 15)
		{
			SPWeb rootWeb = sPSite.RootWeb;
			bool allowUnsafeUpdates = rootWeb.AllowUnsafeUpdates;
			try
			{
				rootWeb.AllowUnsafeUpdates = true;
				rootWeb.Properties["Ratings_FeatureActivated"] = "false";
				rootWeb.Properties.Update();
			}
			finally
			{
				rootWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		SPFeature feature = properties.Feature;
		if (!(feature.Parent is SPSite sPSite))
		{
			throw new SPException(SPResource.GetString("FeatureIsNotSiteScope"));
		}
		if (string.Equals(upgradeActionName, "V14ToV15Upgrade", StringComparison.Ordinal))
		{
			Log.InfoTag(2469900u, "Begin DoV14ToV15Upgrade() [SPSite Url=" + sPSite.RootWeb.Url + "]");
			DoV14ToV15Upgrade(sPSite);
			Log.InfoTag(2469901u, "End DoV14ToV15Upgrade() [SPSite Url=" + sPSite.RootWeb.Url + "]");
		}
		if (string.Equals(upgradeActionName, "SetPushChangesToLists", StringComparison.Ordinal))
		{
			Log.InfoTag(2469902u, "Begin SetPushChangesToLists() [SPSite Url=" + sPSite.RootWeb.Url + "]");
			SetPushChangesToLists(sPSite);
			Log.InfoTag(2469903u, "End SetPushChangesToLists() [SPSite Url=" + sPSite.RootWeb.Url + "]");
		}
	}

	private void DoV14ToV15Upgrade(SPSite site)
	{
		SPWeb rootWeb = site.RootWeb;
		if (!rootWeb.Properties.ContainsKey("Ratings_FeatureActivated") || !(rootWeb.Properties["Ratings_FeatureActivated"] == "true"))
		{
			return;
		}
		bool allowUnsafeUpdates = rootWeb.AllowUnsafeUpdates;
		try
		{
			rootWeb.AllowUnsafeUpdates = true;
			rootWeb.Properties.Remove("Ratings_ImageStripUrl");
			rootWeb.Properties.Remove("Ratings_ImageStripRtlUrl");
			rootWeb.Properties.Remove("Ratings_EmptyIconUrl");
			rootWeb.Properties.Remove("Ratings_NewRatingIconUrl");
			rootWeb.Properties.Remove("Ratings_FeatureActivated");
			rootWeb.Properties.Update();
			UpgradeFields(rootWeb.Fields);
		}
		finally
		{
			rootWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
		}
		checked
		{
			for (int i = 0; i < site.AllWebs.Count; i++)
			{
				SPWeb sPWeb = site.AllWebs[i];
				if (sPWeb == null)
				{
					continue;
				}
				Log.InfoTag(2469904u, "Begin Upgrade Web [SPWeb Url=" + sPWeb.Url + "]");
				bool allowUnsafeUpdates2 = sPWeb.AllowUnsafeUpdates;
				try
				{
					sPWeb.AllowUnsafeUpdates = true;
					for (int j = 0; j < sPWeb.Lists.Count; j++)
					{
						try
						{
							SPList sPList = sPWeb.Lists[j];
							Log.InfoTag(2469905u, string.Concat("Begin DoV14ToV15Upgrade_UpgradeList() [SPList Title=", sPList.Title, " ID=", sPList.ID, "]"));
							DoV14ToV15Upgrade_UpgradeList(sPList, Log);
							Log.InfoTag(2469906u, string.Concat("End DoV14ToV15Upgrade_UpgradeList() [SPList Title=", sPList.Title, " ID=", sPList.ID, "]"));
						}
						catch (Exception ex)
						{
							Log.WarningTag(3686728u, "Exception encountered while upgrading list.  If you encounter issues with ratings on this list, please disable and re-enable Ratings.  Exception: " + ex.ToString());
						}
					}
				}
				catch (Exception ex2)
				{
					Log.WarningTag(3686729u, "Exception encountered while upgrading web.  If you encounter issues with ratings on any List in this Web, please disable and re-enable Ratings on that list.  Exception: " + ex2.ToString());
				}
				finally
				{
					sPWeb.AllowUnsafeUpdates = allowUnsafeUpdates2;
					sPWeb.Dispose();
				}
				Log.InfoTag(2469907u, "End Upgrade Web [SPWeb Url=" + sPWeb.Url + "]");
			}
		}
	}

	private static void DoV14ToV15Upgrade_UpgradeList(SPList list, SPLog log)
	{
		if (list.HasExternalDataSource)
		{
			return;
		}
		try
		{
			log.Info("Cheking existence of AverageRating in list fields");
			bool flag = list.Fields.Contains(RatingsFeatureConstants.RatingsFieldGuid_AverageRating);
			log.Info("AverageRating exists: " + flag);
			string experience = ReputationHelper.GetExperience(list, addProperty: false);
			if (flag && string.IsNullOrEmpty(experience))
			{
				log.Info("Begin: Enabling O15 Ratings");
				ReputationHelper.EnableReputation(list, "Ratings", upgrade: true);
				log.Info("End: Enabling O15 Ratings");
			}
		}
		catch (Exception ex)
		{
			log.Info("Exception during Ratings list upgrade: " + ex.ToString());
		}
	}

	private static void UpgradeFields(SPFieldCollection fields)
	{
		string text = "$Resources:spscore,Ratings_FieldsGroup_15";
		bool flag = false;
		SPField sPField = FunctionalityEnablers.TryGetField(fields, RatingsFeatureConstants.RatingsFieldGuid_AverageRating);
		if (sPField != null)
		{
			if (sPField.ShowInEditForm == true)
			{
				sPField.ShowInEditForm = false;
				flag = true;
			}
			if (sPField.ShowInDisplayForm == true)
			{
				sPField.ShowInDisplayForm = false;
				flag = true;
			}
			if (string.Compare(sPField.Group, text, StringComparison.OrdinalIgnoreCase) != 0)
			{
				sPField.Group = text;
				flag = true;
			}
			if (flag)
			{
				sPField.Update();
				flag = false;
			}
		}
		SPField sPField2 = FunctionalityEnablers.TryGetField(fields, RatingsFeatureConstants.RatingsFieldGuid_RatingCount);
		if (sPField2 != null)
		{
			if (sPField2.ShowInDisplayForm == true)
			{
				sPField2.ShowInDisplayForm = false;
				flag = true;
			}
			if (string.Compare(sPField2.Group, text, StringComparison.OrdinalIgnoreCase) != 0)
			{
				sPField2.Group = text;
				flag = true;
			}
			if (flag)
			{
				sPField2.Update();
				flag = false;
			}
		}
		SPField sPField3 = FunctionalityEnablers.TryGetField(fields, CommunitiesConstants.ContentReputation_DescendantRatingsCount_FieldId);
		if (sPField3 != null)
		{
			string title = "$Resources:spscore,ContentReputation_DescendantRatingsCountFieldName";
			sPField3.Title = title;
			sPField3.Update();
		}
		SPField sPField4 = FunctionalityEnablers.TryGetField(fields, CommunitiesConstants.ContentReputation_LikesCount_FieldId);
		if (sPField4 != null)
		{
			if (string.Compare(sPField4.Group, text, StringComparison.OrdinalIgnoreCase) != 0)
			{
				sPField4.Group = text;
				flag = true;
			}
			if (sPField4.ReadOnlyField)
			{
				sPField4.ReadOnlyField = false;
				flag = true;
			}
			if (sPField4.Hidden)
			{
				sPField4.Hidden = false;
				flag = true;
			}
			if (sPField4.ShowInEditForm == true)
			{
				sPField4.ShowInEditForm = false;
				flag = true;
			}
			if (sPField4.ShowInDisplayForm == true)
			{
				sPField4.ShowInDisplayForm = false;
				flag = true;
			}
			if (sPField4.ShowInNewForm == true)
			{
				sPField4.ShowInNewForm = false;
				flag = true;
			}
			if (flag)
			{
				sPField4.Update();
				flag = false;
			}
		}
	}

	private void SetPushChangesToLists(SPSite site)
	{
		try
		{
			SPField sPField = FunctionalityEnablers.TryGetField(site.RootWeb.Fields, RatingsFeatureConstants.RatingsFieldGuid_AverageRating);
			if (sPField != null && !sPField.PushChangesToLists)
			{
				Log.InfoTag(2469908u, "Set PushChangesToLists for averageRatingField");
				sPField.PushChangesToLists = true;
				sPField.Update();
			}
		}
		catch (SPException exception)
		{
			Log.WarningTag(2742031u, "RatingsFeatureReceiver.SetPushChangesToLists(): Some lists might not have been upgraded to the new Ratings experience because of exception: {0}", exception);
		}
	}

	public RatingsFeatureReceiver()
	{
	}
}
