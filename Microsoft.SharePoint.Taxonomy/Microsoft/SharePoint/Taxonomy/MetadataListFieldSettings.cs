using System;
using System.Reflection;

namespace Microsoft.SharePoint.Taxonomy;

internal class MetadataListFieldSettings
{
	private SPList metadataList;

	private bool? enableKeywords;

	private bool? enablePromotion;

	private Guid guidKeywords = new Guid("{23F27201-BEE3-471e-B2E7-B64FD8B7CA38}");

	internal bool ListHasKeywordsField => metadataList.Fields.Contains(guidKeywords);

	internal bool EnableKeywordsField
	{
		get
		{
			if (!enableKeywords.HasValue)
			{
				enableKeywords = IsKeywordsFieldEnabled(metadataList);
			}
			return enableKeywords.Value;
		}
		set
		{
			enableKeywords = value;
		}
	}

	internal bool EnableMetadataPromotion
	{
		get
		{
			if (!enablePromotion.HasValue)
			{
				enablePromotion = IsMetadataPromotionEnabled(metadataList);
			}
			return enablePromotion.Value;
		}
		set
		{
			enablePromotion = value;
		}
	}

	public MetadataListFieldSettings(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		metadataList = list;
	}

	internal bool IsKeywordsFieldEnabled(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (ListHasKeywordsField)
		{
			return KeywordsFieldExistsInContentTypes(bAdd: false);
		}
		return false;
	}

	internal static bool IsMetadataPromotionEnabled(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		string fullName = executingAssembly.FullName;
		bool flag = false;
		checked
		{
			int num = list.EventReceivers.Count - 1;
			while (num >= 0 && !flag)
			{
				SPEventReceiverDefinition sPEventReceiverDefinition = list.EventReceivers[num];
				if (sPEventReceiverDefinition.Name == "TaxonomyItemAddedAsyncEventReceiver" && sPEventReceiverDefinition.Type == SPEventReceiverType.ItemAdded && sPEventReceiverDefinition.Assembly == fullName)
				{
					flag = true;
				}
				num--;
			}
			return flag;
		}
	}

	internal void Update()
	{
		if (EnableKeywordsField)
		{
			EnsureKeywordsField();
		}
		EnsureListEventHandlers(EnableMetadataPromotion);
	}

	private void EnsureKeywordsField()
	{
		SPField sPField = null;
		if (!metadataList.Fields.Contains(guidKeywords))
		{
			SPWeb parentWeb = metadataList.ParentWeb;
			sPField = parentWeb.AvailableFields[guidKeywords];
			metadataList.Fields.Add(sPField);
		}
		else
		{
			KeywordsFieldExistsInContentTypes(bAdd: true);
		}
	}

	private void EnsureListEventHandlers(bool bAdd)
	{
		Assembly executingAssembly = Assembly.GetExecutingAssembly();
		string fullName = executingAssembly.FullName;
		if (bAdd)
		{
			TaxonomyField.AddEventReceiverIfNotExists(metadataList.EventReceivers, SPEventReceiverType.ItemAdded, fullName, "Microsoft.SharePoint.Taxonomy.TaxonomyItemAsyncEventReceiver", "TaxonomyItemAddedAsyncEventReceiver", SPEventReceiverSynchronization.Asynchronous);
			TaxonomyField.AddEventReceiverIfNotExists(metadataList.EventReceivers, SPEventReceiverType.ItemUpdated, fullName, "Microsoft.SharePoint.Taxonomy.TaxonomyItemAsyncEventReceiver", "TaxonomyItemUpdatedEventReceiver", SPEventReceiverSynchronization.Asynchronous);
			return;
		}
		checked
		{
			for (int num = metadataList.EventReceivers.Count - 1; num >= 0; num--)
			{
				SPEventReceiverDefinition sPEventReceiverDefinition = metadataList.EventReceivers[num];
				if (sPEventReceiverDefinition.Name == "TaxonomyItemAddedAsyncEventReceiver" && sPEventReceiverDefinition.Type == SPEventReceiverType.ItemAdded && sPEventReceiverDefinition.Assembly == fullName)
				{
					sPEventReceiverDefinition.Delete();
				}
				else if (sPEventReceiverDefinition.Name == "TaxonomyItemUpdatedEventReceiver" && sPEventReceiverDefinition.Type == SPEventReceiverType.ItemUpdated && sPEventReceiverDefinition.Assembly == fullName)
				{
					sPEventReceiverDefinition.Delete();
				}
			}
		}
	}

	internal bool KeywordsFieldExistsInContentTypes(bool bAdd)
	{
		SPField sPField = null;
		bool result = true;
		if (!metadataList.AllowContentTypes)
		{
			return result;
		}
		foreach (SPContentType contentType in metadataList.ContentTypes)
		{
			if ((!contentType.Id.IsChildOf(SPBuiltInContentTypeId.Document) && !contentType.Id.IsChildOf(SPBuiltInContentTypeId.DocumentSet)) || contentType.FieldLinks[guidKeywords] != null)
			{
				continue;
			}
			if (bAdd)
			{
				bool flag = contentType.Sealed;
				bool readOnly = contentType.ReadOnly;
				try
				{
					if (flag || readOnly)
					{
						contentType.Sealed = false;
						contentType.ReadOnly = false;
					}
					if (sPField == null)
					{
						SPWeb parentWeb = metadataList.ParentWeb;
						sPField = parentWeb.AvailableFields[guidKeywords];
					}
					SPFieldLink fieldLink = new SPFieldLink(sPField);
					contentType.FieldLinks.Add(fieldLink);
					contentType.Update(updateChildren: false, throwOnSealedOrReadOnly: false);
				}
				finally
				{
					if (flag || readOnly)
					{
						contentType.Sealed = flag;
						contentType.ReadOnly = readOnly;
						contentType.Update(updateChildren: false, throwOnSealedOrReadOnly: false);
					}
				}
			}
			else
			{
				result = false;
				if (!bAdd)
				{
					break;
				}
			}
		}
		return result;
	}
}
