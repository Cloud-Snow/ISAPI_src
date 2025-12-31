using System;
using System.Collections.Generic;
using System.Text;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Publishing.Internal.Upgrade;

internal static class ContentTypeHelper
{
	private delegate void FieldOperation(SPField field);

	public static void UpdateGhostedContentTypeAfterUpgrade(SPWeb web, SPContentType siteContentType, SPContentTypeCollection siteContentTypes)
	{
		ULS.SendTraceTag(913846392u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentTypeHelper.UpdateGhostedContentTypeAfterUpgrade(web = {0}, siteContentType={1}", web.Url, siteContentType.Name);
		ContentTypeRelationships contentTypeRelationships = new ContentTypeRelationships(siteContentTypes);
		List<SPContentType> list = new List<SPContentType>();
		List<SPContentType> allDerivedTypes = contentTypeRelationships.GetAllDerivedTypes(siteContentType.Id);
		allDerivedTypes.Add(siteContentType);
		foreach (SPContentType item in allDerivedTypes)
		{
			if (item.Sealed)
			{
				ULS.SendTraceTag(913846393u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Temporarily unseal content type {0}", item.Name);
				item.Sealed = false;
				UpdateConflictDetector.Detector.ReportChange(item);
				item.Update();
				list.Add(item);
			}
		}
		UpdateConflictDetector.Detector.ReportChange(siteContentType);
		if (!string.IsNullOrEmpty(siteContentType.DocumentTemplate))
		{
			siteContentType.DocumentTemplate = siteContentType.DocumentTemplate;
		}
		siteContentType.Update(updateChildren: true);
		UpdateGhostedContentTypeAfterUpgrade(web, siteContentType, contentTypeRelationships, list);
		using SPWeb sPWeb = web.Site.OpenWeb(web.ID);
		SPContentTypeCollection contentTypes = sPWeb.ContentTypes;
		foreach (SPContentType item2 in list)
		{
			SPContentType sPContentType = contentTypes[item2.Id];
			ULS.SendTraceTag(913846576u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Re-seal content type {0}", sPContentType.Name);
			sPContentType.Sealed = true;
			UpdateConflictDetector.Detector.ReportChange(sPContentType);
			sPContentType.Update();
		}
	}

	private static void UpdateGhostedContentTypeAfterUpgrade(SPWeb web, SPContentType siteContentType, ContentTypeRelationships contentTypeRelations, List<SPContentType> contentTypesToBeResealed)
	{
		_ = web.Site;
		IList<SPContentTypeUsage> usages = SPContentTypeUsage.GetUsages(siteContentType);
		List<SPContentType> directDerivedTypes = contentTypeRelations.GetDirectDerivedTypes(siteContentType.Id);
		foreach (SPContentType item in directDerivedTypes)
		{
			UpdateGhostedContentTypeAfterUpgrade(web, item, contentTypeRelations, contentTypesToBeResealed);
		}
		foreach (SPContentTypeUsage item2 in usages)
		{
			if (!item2.IsUrlToList)
			{
				continue;
			}
			string requestUrl = web.Site.MakeFullUrl(item2.Url);
			using SPSite sPSite = new SPSite(requestUrl);
			using SPWeb sPWeb = sPSite.OpenWeb();
			SPList list = sPWeb.GetList(item2.Url);
			UpdateContentTypeOnList(list, siteContentType);
		}
	}

	public static void Delete(SPContentType contentType)
	{
		if (contentType == null)
		{
			ULS.SendTraceTag(913846577u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "ContentTypeHelper.Delete: content type not found");
		}
		ULS.SendTraceTag(913846578u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "ContentTypeHelper.Delete: Delete content type {0}", contentType.Name);
		if (contentType.Sealed)
		{
			contentType.Sealed = false;
			UpdateConflictDetector.Detector.ReportChange(contentType);
			contentType.Update(updateChildren: true);
		}
		try
		{
			contentType.Delete();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(913846579u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "ContentTypeHelper.Delete: Failed to delete content type");
			TraceDependentUrls(contentType);
			throw ex;
		}
	}

	private static void TraceDependentUrls(SPContentType contentType)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("TraceDependentUrls: content type {0}: ", contentType.Name);
		IList<SPContentTypeUsage> usages = SPContentTypeUsage.GetUsages(contentType);
		foreach (SPContentTypeUsage item in usages)
		{
			stringBuilder.AppendFormat("used by {0}, is list ={1};", item.Url, item.IsUrlToList);
		}
		ULS.SendTraceTag(913846580u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0}", stringBuilder.ToString());
	}

	private static void FindMissingField(SPFieldCollection targetFields, SPFieldCollection referenceFields, FieldOperation missingFieldCallback)
	{
		foreach (SPField targetField in targetFields)
		{
			SPField sPField2;
			try
			{
				sPField2 = referenceFields[targetField.Id];
			}
			catch (ArgumentException)
			{
				sPField2 = null;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(930046573u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "ContentTypeHelper.FindMissingField(): failed when accessing field (InternalName={0}, id={1}), with exception {2}", targetField.InternalName, targetField.Id.ToString(), ex2.ToString());
				throw;
			}
			if (sPField2 == null)
			{
				missingFieldCallback(targetField);
			}
		}
	}

	private static void EnsureFieldCanBeDeleted(SPField field)
	{
		string text = field.SchemaXml;
		bool flag = false;
		if (text.Contains("Hidden=\"TRUE\""))
		{
			ULS.SendTraceTag(930046574u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentTypeHelper.EnsureFieldCanBeDeleted.EnsureFieldCanBeDeleted(field={0}): change Hidden attribute from true to false", field.InternalName);
			text = text.Replace("Hidden=\"TRUE\"", "Hidden=\"FALSE\"");
			flag = true;
		}
		if (text.Contains("ReadOnly=\"TRUE\""))
		{
			ULS.SendTraceTag(930046575u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentTypeHelper.EnsureFieldCanBeDeleted.EnsureFieldCanBeDeleted(field={0}): change ReadOnly attribute from true to false", field.InternalName);
			text = text.Replace("ReadOnly=\"TRUE\"", "ReadOnly=\"FALSE\"");
			flag = true;
		}
		if (flag)
		{
			field.SchemaXml = text;
		}
	}

	internal static void UpdateContentTypeOnList(SPList list, SPContentType contentType)
	{
		bool changed = false;
		ULS.SendTraceTag(930046576u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentTypeHelper.UpdateContentTypeOnList(list={0}, contentType={1}) Enter", list.DefaultViewUrl, contentType.Name);
		SPContentTypeCollection contentTypes = list.ContentTypes;
		SPContentType sPContentType = CommonUtilities.FindContentTypeOnList(contentTypes, contentType.Id);
		if (sPContentType != null)
		{
			SPFieldCollection fields = contentType.Fields;
			SPFieldCollection listFields = list.Fields;
			SPFieldCollection fields2 = sPContentType.Fields;
			ULS.SendTraceTag(930046577u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentTypeHelper.UpdateContentTypeOnList(): Add fields that existing in siteFields but not in listFields");
			FindMissingField(fields, listFields, delegate(SPField missingField)
			{
				ULS.SendTraceTag(913846582u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Adding missing field {0}", missingField.InternalName);
				listFields.Add(missingField);
				changed = true;
			});
			ULS.SendTraceTag(930046578u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ContentTypeHelper.UpdateContentTypeOnList(): Delete fields that existing in listFields but not in siteFields");
			FindMissingField(fields2, fields, delegate(SPField extraField)
			{
				SPField sPField = null;
				try
				{
					sPField = listFields[extraField.Id];
				}
				catch (Exception ex)
				{
					sPField = null;
					ULS.SendTraceTag(930379627u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentTypeHelper.FindMissingField(): skipping field not found (InternalName={0}, id={1}), with exception {2}", extraField.InternalName, extraField.Id.ToString(), ex.ToString());
				}
				if (sPField != null)
				{
					ULS.SendTraceTag(913846583u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Delete extra field {0}", sPField.InternalName);
					if (sPField.Sealed)
					{
						sPField.Sealed = false;
					}
					EnsureFieldCanBeDeleted(sPField);
					listFields.Delete(sPField.InternalName);
					changed = true;
				}
			});
		}
		if (changed)
		{
			list.Update();
		}
		ULS.SendTraceTag(930046579u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ContentTypeHelper.UpdateContentTypeOnList() Exit");
	}
}
