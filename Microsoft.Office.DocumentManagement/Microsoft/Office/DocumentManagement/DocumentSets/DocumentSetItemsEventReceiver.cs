using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

internal class DocumentSetItemsEventReceiver : SPItemEventReceiver
{
	public override void ItemAdded(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.AfterProperties["ContentTypeId"] != null && new SPContentTypeId((string)properties.AfterProperties["ContentTypeId"]).IsChildOf(DocumentSetTemplate.Id))
		{
			string text = (string)properties.ListItem.Properties["docset_SkipProvision"];
			if (text == null || text != bool.TrueString)
			{
				DocumentSet documentSet = DocumentSet.GetDocumentSet(properties.ListItem.Folder);
				documentSet.Provision(bProvisionDefaultContent: true);
			}
			ULS.SendTraceTag(3539604u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Medium, "FeatureUsageEvent: Document Set created at {0}", properties.ListItem.Folder.Url);
		}
	}

	public override void ItemAdding(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.AfterProperties["ContentTypeId"] == null)
		{
			ItemUpdating(properties);
			return;
		}
		SPContentTypeId sPContentTypeId = new SPContentTypeId((string)properties.AfterProperties["ContentTypeId"]);
		if (sPContentTypeId.IsChildOf(DocumentSetTemplate.Id))
		{
			properties.AfterProperties["HTML_x0020_File_x0020_Type"] = "Sharepoint.DocumentSet";
		}
		if (!string.IsNullOrEmpty(properties.AfterUrl) && !sPContentTypeId.IsChildOf(SPBuiltInContentTypeId.Folder))
		{
			ItemUpdating(properties);
		}
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		ULS.SendTraceTag(7475277u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSetItemsEventReceiver.ItemUpdating started");
		if (string.IsNullOrEmpty(properties.AfterUrl) || (properties.AfterProperties["ContentTypeId"] != null && new SPContentTypeId((string)properties.AfterProperties["ContentTypeId"]).IsChildOf(SPBuiltInContentTypeId.Folder)))
		{
			return;
		}
		if (properties.AfterProperties["_docset_NoMedatataSyncRequired"] != null)
		{
			bool.TryParse((string)properties.AfterProperties["_docset_NoMedatataSyncRequired"], out var result);
			if (result)
			{
				properties.AfterProperties["_docset_NoMedatataSyncRequired"] = bool.FalseString;
				return;
			}
		}
		int num = properties.AfterUrl.LastIndexOf('/');
		if (num <= 0)
		{
			return;
		}
		string additionalNodes = properties.AfterUrl.Substring(0, num);
		using (SPWeb sPWeb = properties.Web)
		{
			additionalNodes = SPUrlUtility.CombineUrl(sPWeb.ServerRelativeUrl, additionalNodes);
			SPListItem listItem = sPWeb.GetListItem(additionalNodes);
			DocumentSet documentSet = DocumentSet.FindParentDocumentSet(listItem);
			if (documentSet == null)
			{
				return;
			}
			DocumentSetTemplate contentTypeTemplate = documentSet.ContentTypeTemplate;
			SharedFieldCollection sharedFields = contentTypeTemplate.SharedFields;
			foreach (SPField item in sharedFields)
			{
				ULS.SendTraceTag(7475278u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSetItemsEventReceiver.ItemUpdating processing shared field {0}", item.InternalName);
				try
				{
					if (properties.AfterUrl == null)
					{
						goto IL_0181;
					}
					string afterUrl = properties.AfterUrl;
					if (!DocumentSet.ShouldSkipItem(afterUrl))
					{
						goto IL_0181;
					}
					goto end_IL_0163;
					IL_0181:
					if (item.TypeAsString == "TaxonomyFieldType" || item.TypeAsString == "TaxonomyFieldTypeMulti")
					{
						TaxonomyField taxonomyField = item as TaxonomyField;
						string unescapedInternalName = DocumentSet.GetUnescapedInternalName(item.InternalName);
						string unescapedInternalName2 = DocumentSet.GetUnescapedInternalName(documentSet.ContentType.Fields[taxonomyField.TextField].InternalName);
						if (unescapedInternalName == "TaxKeyword")
						{
							properties.AfterProperties[unescapedInternalName] = ";#";
						}
						else
						{
							properties.AfterProperties[unescapedInternalName] = taxonomyField.GetValidatedString(documentSet.Item[item.Id]);
						}
						if (documentSet.Item[item.Id] != null)
						{
							properties.AfterProperties[unescapedInternalName2] = documentSet.Item[item.Id].ToString();
						}
						else
						{
							properties.AfterProperties[unescapedInternalName2] = null;
						}
						continue;
					}
					string unescapedInternalName3 = DocumentSet.GetUnescapedInternalName(item.InternalName);
					if (item is SPFieldLookup sPFieldLookup)
					{
						if (!sPFieldLookup.AllowMultipleValues)
						{
							string validatedString = item.GetValidatedString(documentSet.Item[item.Id]);
							if (!string.IsNullOrEmpty(validatedString))
							{
								string s = validatedString.Substring(0, validatedString.IndexOf(';'));
								int result2 = 0;
								if (int.TryParse(s, out result2))
								{
									properties.AfterProperties[unescapedInternalName3] = result2;
								}
							}
						}
						else
						{
							properties.AfterProperties[unescapedInternalName3] = item.GetValidatedString(documentSet.Item[item.Id]);
						}
					}
					else if (item is SPFieldNumber)
					{
						properties.AfterProperties[unescapedInternalName3] = documentSet.Item[item.Id];
					}
					else
					{
						properties.AfterProperties[unescapedInternalName3] = item.GetValidatedString(documentSet.Item[item.Id]);
					}
					end_IL_0163:;
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(7475279u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Unexpected, "DocSet properties copying failed for field {0} with exception: {1}", item.InternalName, ex.ToString());
				}
			}
		}
		ULS.SendTraceTag(7475280u, ULSCat.msoulscat_DLC_DocumentSets, ULSTraceLevel.Verbose, "DocumentSetItemsEventReceiver.ItemUpdating completed");
	}
}
