using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class RatingsUtility
{
	public static void EnsureRatingsFieldsForList(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		SPFieldCollection fields = list.Fields;
		SPFieldCollection availableFields = list.ParentWeb.AvailableFields;
		SPField sPField = null;
		SPField sPField2 = null;
		if (!fields.Contains(FieldId.AverageRatings))
		{
			sPField = availableFields[FieldId.AverageRatings];
			list.Fields.AddFieldAsXml(sPField.SchemaXmlWithResourceTokens, addToDefaultView: true, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint | SPAddFieldOptions.AddFieldToDefaultView);
		}
		if (!fields.Contains(FieldId.RatingsCount) && availableFields.Contains(FieldId.RatingsCount))
		{
			sPField2 = availableFields[FieldId.RatingsCount];
			list.Fields.AddFieldAsXml(sPField2.SchemaXmlWithResourceTokens, addToDefaultView: false, SPAddFieldOptions.AddToAllContentTypes | SPAddFieldOptions.AddFieldInternalNameHint);
		}
		list.Update();
		SPFieldLink sPFieldLink = null;
		SPFieldLink sPFieldLink2 = null;
		if (sPField != null)
		{
			sPFieldLink = new SPFieldLink(sPField);
		}
		if (sPField2 != null)
		{
			sPFieldLink2 = new SPFieldLink(sPField2);
		}
		for (int i = 0; i < list.ContentTypes.Count; i = checked(i + 1))
		{
			SPContentType sPContentType = list.ContentTypes[i];
			if (sPContentType == null || sPContentType.Sealed)
			{
				continue;
			}
			try
			{
				bool readOnly = sPContentType.ReadOnly;
				if (readOnly)
				{
					sPContentType.ReadOnly = false;
					sPContentType.Update();
				}
				try
				{
					bool flag = false;
					if (sPFieldLink != null && sPContentType.FieldLinks[sPFieldLink.Id] == null)
					{
						sPContentType.FieldLinks.Add(sPFieldLink);
						flag = true;
					}
					if (sPFieldLink2 != null && sPContentType.FieldLinks[sPFieldLink2.Id] == null)
					{
						sPContentType.FieldLinks.Add(sPFieldLink2);
						flag = true;
					}
					if (flag)
					{
						sPContentType.Update();
					}
				}
				finally
				{
					if (sPContentType.ReadOnly != readOnly)
					{
						sPContentType.ReadOnly = readOnly;
						sPContentType.Update();
					}
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(2462613u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.High, "Adding Ratings fields to content type [{0}] failed: {1}", sPContentType.Name, ex.Message);
			}
		}
	}
}
