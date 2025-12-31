using Microsoft.SharePoint.Marketplace.CorporateCuratedGallery;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.AutoHostedAppLicensing;

internal class SPAutoHostedAppLicensingFeatureReceiver : SPFeatureReceiver
{
	private SPLog log;

	private SPLog Log
	{
		get
		{
			if (log == null)
			{
				log = SPLog.GetInstance(GetType());
			}
			return log;
		}
	}

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		base.FeatureActivated(properties);
		using SPSite sPSite = (SPSite)properties.Feature.Parent;
		using SPWeb sPWeb = sPSite.OpenWeb();
		SPFeature sPFeature = sPWeb.Features[GuidConstants.CorporateCatalogFeatureID];
		if (sPFeature == null)
		{
			sPWeb.Features.Add(GuidConstants.CorporateCatalogFeatureID);
		}
		SPField sPField = null;
		foreach (SPField field in sPWeb.Fields)
		{
			if (field.Id == AutoHostedAppLicensingConstants.AutoHostedAppLicensesAssignedFieldID)
			{
				sPField = field;
				break;
			}
		}
		if (sPField == null)
		{
			Log.ErrorTag(2467137u, "Cannot find autohosted app licenses assigned field {0}.", AutoHostedAppLicensingConstants.AutoHostedAppLicensesAssignedFieldID);
			return;
		}
		SPList listByTemplateFeatureId = SPCorporateCuratedGalleryHelper.GetListByTemplateFeatureId(sPWeb, "0AC11793-9C2F-4CAC-8F22-33F93FAC18F2");
		if (listByTemplateFeatureId == null)
		{
			Log.ErrorTag(2467138u, "Cannot find app catalog list on site {0}.", sPWeb.Url);
			return;
		}
		SPContentType sPContentType = listByTemplateFeatureId.ContentTypes[listByTemplateFeatureId.ContentTypes.BestMatch(new SPContentTypeId("0x01010C"))];
		if (listByTemplateFeatureId == null)
		{
			Log.ErrorTag(2467139u, "Cannot find app catalog content type on list {0}.", listByTemplateFeatureId.ID);
			return;
		}
		listByTemplateFeatureId.Fields.Add(sPField);
		listByTemplateFeatureId.Update();
		Log.VerboseTag(2467140u, "List {0} updated.", listByTemplateFeatureId.ID);
		SPFieldLink fieldLink = new SPFieldLink(sPField);
		sPContentType.ReadOnly = false;
		sPContentType.FieldLinks.Add(fieldLink);
		sPContentType.ReadOnly = true;
		sPContentType.Update();
		Log.VerboseTag(2467141u, "Content Type {0} updated.", sPContentType.Id);
		SPView defaultView = listByTemplateFeatureId.DefaultView;
		defaultView.ViewFields.Add(sPField);
		defaultView.Update();
		Log.VerboseTag(2467142u, "Default View {0} updated .", defaultView.ID);
	}
}
