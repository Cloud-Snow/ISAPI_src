using System;
using System.Collections;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls.FieldTypes;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SPFieldTargetTo : SPField
{
	internal const string AllowGlobalAudience = "AllowGlobalAudience";

	internal const string AllowDL = "AllowDL";

	internal const string AllowSPGroup = "AllowSPGroup";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			SPFieldTargetToControl sPFieldTargetToControl = new SPFieldTargetToControl();
			sPFieldTargetToControl.FieldName = base.InternalName;
			sPFieldTargetToControl.AudienceTypes = GetAudienceType(this);
			sPFieldTargetToControl.Required = base.Required;
			return sPFieldTargetToControl;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="fields"></param>
	/// <param name="fieldName"></param>
	public SPFieldTargetTo(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="fields"></param>
	/// <param name="typeName"></param>
	/// <param name="displayName"></param>
	public SPFieldTargetTo(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="op"></param>
	public override void OnAdded(SPAddFieldOptions op)
	{
		SetCustomProperty("AllowGlobalAudience", true);
		SetCustomProperty("AllowDL", true);
		SetCustomProperty("AllowSPGroup", true);
		Update();
	}

	public override string GetFieldValueAsHtml(object value)
	{
		return GetFieldValueAsText(value);
	}

	public override string GetFieldValueAsText(object value)
	{
		string text = (string)value;
		if (string.IsNullOrEmpty(text))
		{
			return null;
		}
		string[] globalAudienceIDs = null;
		string[] dlDistinguishedNames = null;
		string[] sharePointGroupNames = null;
		bool flag = true;
		int audienceIDsFromText = AudienceManager.GetAudienceIDsFromText(text, out globalAudienceIDs, out dlDistinguishedNames, out sharePointGroupNames);
		StringBuilder stringBuilder = new StringBuilder(checked(audienceIDsFromText * 32));
		AudienceManager audienceManager = AudienceLoader.GetAudienceLoader().GetAudienceManager();
		ArrayList arrayList = new ArrayList(globalAudienceIDs.Length);
		string[] array = globalAudienceIDs;
		foreach (string text2 in array)
		{
			try
			{
				arrayList.Add(new Guid(text2));
			}
			catch (FormatException)
			{
				ULS.SendTraceTag(1664185970u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPFieldTargetTo.GetFieldValueAsText() failed to parse Guid value = '{0}'.", text2);
			}
		}
		if (arrayList.Count > 0)
		{
			try
			{
				ArrayList audienceNames = audienceManager.GetAudienceNames(arrayList);
				foreach (AudienceNameID item in audienceNames)
				{
					if (!flag)
					{
						stringBuilder.Append(StringResourceManager.GetString("PropertyOutputSeparator_Comma"));
					}
					stringBuilder.Append(item.AudienceName);
					flag = false;
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1664185971u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPFieldTargetTo.GetFieldValueAsHtml() failed to load global audiences. Exception: {0}", ex2);
			}
		}
		MemberGroupManager memberGroupManager = new MemberGroupManager(audienceManager.UserProfileApplicationProxy, audienceManager.PartitionID);
		string[] array2 = dlDistinguishedNames;
		foreach (string text3 in array2)
		{
			try
			{
				MemberGroup memberGroupBySourceAndSourceReference = memberGroupManager.GetMemberGroupBySourceAndSourceReference(PrivacyPolicyIdConstants.MembershipsFromDistributionLists, text3);
				if (!flag)
				{
					stringBuilder.Append(StringResourceManager.GetString("PropertyOutputSeparator_Comma"));
				}
				stringBuilder.Append(memberGroupBySourceAndSourceReference.DisplayName);
				flag = false;
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(1664185972u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SPFieldTargetTo.GetFieldValueAsHtml() failed to load distribution list '{0}'. Exception: {1}", text3, ex3);
			}
		}
		if (HttpContext.Current != null)
		{
			string[] array3 = sharePointGroupNames;
			foreach (string value2 in array3)
			{
				if (!string.IsNullOrEmpty(value2))
				{
					if (!flag)
					{
						stringBuilder.Append(StringResourceManager.GetString("PropertyOutputSeparator_Comma"));
					}
					stringBuilder.Append(value2);
					flag = false;
				}
			}
		}
		return stringBuilder.ToString();
	}

	internal static AudienceEditor.AudienceType GetAudienceType(SPFieldTargetTo field)
	{
		return GetAudienceType(field.GetCustomProperty("AllowGlobalAudience") == null || (bool)field.GetCustomProperty("AllowGlobalAudience"), field.GetCustomProperty("AllowDL") == null || (bool)field.GetCustomProperty("AllowDL"), field.GetCustomProperty("AllowSPGroup") == null || (bool)field.GetCustomProperty("AllowSPGroup"));
	}

	internal static AudienceEditor.AudienceType GetAudienceType(bool allowGlobalAudience, bool allowDL, bool allowSPGroup)
	{
		return (AudienceEditor.AudienceType)((allowDL ? 2 : 0) | (allowSPGroup ? 4 : 0) | (allowGlobalAudience ? 1 : 0));
	}

	internal bool GetBooleanCustomProperty(string propertyName, bool defaultValueToUse)
	{
		object customProperty = GetCustomProperty(propertyName);
		if (customProperty == null)
		{
			return defaultValueToUse;
		}
		return (bool)customProperty;
	}

	internal static string GetCreateFieldAsXml()
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Field");
		xmlElement.SetAttribute("ID", "61cbb965-1e04-4273-b658-eedaa662f48d");
		xmlElement.SetAttribute("Type", "TargetTo");
		xmlElement.SetAttribute("Name", "TargetTo");
		xmlElement.SetAttribute("DisplayName", StringResourceManager.GetString("ProfileStore_PublishedLinks_TargetToField"));
		xmlElement.SetAttribute("Required", "FALSE");
		return xmlElement.OuterXml;
	}
}
