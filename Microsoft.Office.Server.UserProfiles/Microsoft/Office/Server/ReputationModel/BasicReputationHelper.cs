using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.ReputationModel;

internal static class BasicReputationHelper
{
	private const int ERROR_CHECKOUT_REQUIRED = -2147024738;

	private const int ERROR_DOCUMENTLOCKED = -2130575306;

	private const int ERROR_CHECKED_OUT = -2130245362;

	internal static bool EnsureReputation(SPListItem item)
	{
		bool upgradePerformed = false;
		SPList list = item.ParentList;
		string experience = GetExperience(list, addProperty: false);
		if (string.IsNullOrEmpty(experience))
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(list.ParentWeb.Url);
				using SPWeb sPWeb = sPSite.OpenWeb();
				SPList list2 = sPWeb.Lists[list.ID];
				EnableReputation(list2, "Ratings", upgrade: true);
				upgradePerformed = true;
			});
		}
		return upgradePerformed;
	}

	internal static void EnableReputation(SPList list, string experience, bool upgrade = false)
	{
		List<SPField> list2 = new List<SPField>();
		SPField sPField = null;
		string empty = string.Empty;
		foreach (Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<Guid, string> reputationAllField in Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.reputationAllFields)
		{
			bool flag = false;
			empty = EnsureField(list, reputationAllField.Key);
			sPField = list.Fields.GetFieldByInternalName(empty);
			if (sPField != null)
			{
				if (reputationAllField.Value == experience && reputationAllField.Key != Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatingCount)
				{
					list2.Add(sPField);
				}
				if ((reputationAllField.Key == Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId || reputationAllField.Key == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating) && string.IsNullOrEmpty(sPField.JSLink))
				{
					sPField.JSLink = "sp.ui.reputation.js";
					flag = true;
				}
				if ((experience == "Likes" && reputationAllField.Key == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating) || (experience == "Ratings" && reputationAllField.Key == Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId))
				{
					sPField.ShowInDisplayForm = false;
					flag = true;
				}
				else if ((experience == "Likes" && reputationAllField.Key == Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId) || (experience == "Ratings" && reputationAllField.Key == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating))
				{
					sPField.ShowInDisplayForm = true;
					flag = true;
				}
				if (upgrade)
				{
					flag = UpgradeField(sPField);
				}
				if (flag)
				{
					sPField.Update();
				}
			}
		}
		List<SPView> list3 = new List<SPView>();
		if (list.BaseTemplate == SPListTemplateType.DiscussionBoard || list.BaseTemplate == SPListTemplateType.Posts)
		{
			foreach (SPView view in list.Views)
			{
				if (list.BaseTemplate != SPListTemplateType.DiscussionBoard || !(view.BaseViewID == "1"))
				{
					list3.Add(view);
				}
			}
		}
		else
		{
			list3.Add(list.Views[list.DefaultView.ID]);
		}
		foreach (SPView item in list3)
		{
			bool flag2 = false;
			List<string> list4 = new List<string>();
			foreach (SPField item2 in list2)
			{
				if (!item.ViewFields.Exists(item2.InternalName))
				{
					item.ViewFields.Add(item2.InternalName);
					flag2 = true;
				}
				if (item2.Id == Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikedBy_FieldId || item2.Id == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatedBy || item2.Id == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_Ratings)
				{
					list4.Add(item2.InternalName);
				}
			}
			try
			{
				if (flag2)
				{
					item.Update();
					flag2 = false;
				}
				if (list4.Count > 0)
				{
					SetViewFieldAttribute(item, list4.ToArray(), "Explicit", bool.TrueString.ToUpperInvariant());
					item.Update();
				}
			}
			catch (SPException ex)
			{
				if (ex.ErrorCode == -2147024738 || ex.ErrorCode == -2130575306 || ex.ErrorCode == -2130245362)
				{
					ULS.SendTraceTag(2742028u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "BasicReputationHelper.EnableReputation: Skipping adding Rating fields to view: {0} because of exception: {1}", item.Url, ex);
					continue;
				}
				throw;
			}
		}
		SetExperience(list, experience);
	}

	internal static string GetExperience(SPList list, bool addProperty)
	{
		string text = string.Empty;
		if (list.RootFolder.Properties.ContainsKey("Ratings_VotingExperience"))
		{
			text = list.RootFolder.Properties["Ratings_VotingExperience"].ToString();
		}
		else if (addProperty)
		{
			list.RootFolder.Properties.Add("Ratings_VotingExperience", text);
		}
		return text;
	}

	internal static void SetExperience(SPList list, string experience, bool skipIfExists = false)
	{
		string experience2 = GetExperience(list, addProperty: true);
		if ((!skipIfExists || string.IsNullOrEmpty(experience2)) && experience != experience2)
		{
			bool allowUnsafeUpdates = list.ParentWeb.AllowUnsafeUpdates;
			list.ParentWeb.AllowUnsafeUpdates = true;
			try
			{
				list.RootFolder.Properties["Ratings_VotingExperience"] = experience;
				list.RootFolder.Update();
			}
			finally
			{
				list.ParentWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	internal static void SetViewFieldAttribute(SPView view, string[] fieldNames, string attributeName, string attributeValue)
	{
		string text = string.Empty;
		if (view != null)
		{
			text = view.GetViewXml();
		}
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		try
		{
			using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(text));
			xmlTextReader.DtdProcessing = DtdProcessing.Parse;
			xmlDocument.Load(xmlTextReader);
		}
		catch (XmlException ex)
		{
			ULS.SendTraceTag(2495170u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "ReputationHelper.SetViewFieldAttribute: View xml parse error: " + ex.Message);
		}
		foreach (string text2 in fieldNames)
		{
			XmlNode xmlNode = xmlDocument.SelectSingleNode("View/ViewFields/FieldRef[@Name=\"" + text2 + "\"]");
			if (xmlNode != null)
			{
				XmlAttribute xmlAttribute = xmlDocument.CreateAttribute(attributeName);
				xmlAttribute.Value = attributeValue;
				xmlNode.Attributes.SetNamedItem(xmlAttribute);
			}
		}
		view.SetViewXml(xmlDocument.OuterXml);
	}

	private static string EnsureField(SPList list, Guid fieldID)
	{
		SPFieldCollection fields = list.Fields;
		SPFieldCollection availableFields = list.ParentWeb.AvailableFields;
		SPField sPField = null;
		string empty = string.Empty;
		sPField = availableFields[fieldID];
		if (!fields.Contains(fieldID))
		{
			return fields.AddFieldAsXml(sPField.SchemaXmlWithResourceTokens, addToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		}
		return sPField.InternalName;
	}

	private static bool UpgradeField(SPField field)
	{
		bool result = false;
		if (field.Id == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_AverageRating || field.Id == Microsoft.Office.Server.ReputationModel.RatingsFeatureConstants.RatingsFieldGuid_RatingCount || field.Id == Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId)
		{
			if (field.ShowInEditForm == true)
			{
				field.ShowInEditForm = false;
			}
			if (field.ShowInDisplayForm == true)
			{
				field.ShowInDisplayForm = false;
			}
			string text = "$Resources:spscore,Ratings_FieldsGroup_15";
			if (string.Compare(field.Group, text, StringComparison.OrdinalIgnoreCase) != 0)
			{
				field.Group = text;
			}
			if (field.Id == Microsoft.Office.Server.ReputationModel.CommunitiesConstants.ContentReputation_LikesCount_FieldId)
			{
				if (field.ReadOnlyField)
				{
					field.ReadOnlyField = false;
				}
				if (field.Hidden)
				{
					field.Hidden = false;
				}
				if (field.ShowInNewForm == true)
				{
					field.ShowInNewForm = false;
				}
			}
			result = true;
		}
		return result;
	}
}
