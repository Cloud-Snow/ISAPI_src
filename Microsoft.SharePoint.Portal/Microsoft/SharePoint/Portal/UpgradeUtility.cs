using System;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.SharePoint.Portal;

internal sealed class UpgradeUtility
{
	private UpgradeUtility()
	{
	}

	internal static void ReactivateFeature(SPLog log, SPFeatureCollection features, Guid featureId, bool addIfMissing)
	{
		if (log == null)
		{
			throw new ArgumentNullException("log");
		}
		if (features == null)
		{
			throw new ArgumentNullException("features");
		}
		if (features[featureId] != null)
		{
			log.Info("Reactivating feature " + featureId.ToString());
			try
			{
				features.Remove(featureId, force: true);
				features.Add(featureId, force: true);
				return;
			}
			catch (Exception ex)
			{
				log.Info("Unable to activate feature (" + featureId.ToString() + "):" + ex.ToString());
				throw;
			}
		}
		if (addIfMissing)
		{
			log.Info("Activating feature " + featureId.ToString());
			try
			{
				features.Add(featureId, force: true);
			}
			catch (Exception ex2)
			{
				log.Info("Unable to activate feature (" + featureId.ToString() + "):" + ex2.ToString());
				throw;
			}
		}
	}

	internal static void DeactivateFeature(SPLog log, SPFeatureCollection features, Guid featureId)
	{
		if (log == null)
		{
			throw new ArgumentNullException("log");
		}
		if (features == null)
		{
			throw new ArgumentNullException("features");
		}
		if (features[featureId] != null)
		{
			log.Info("Deactivating feature " + featureId.ToString());
			try
			{
				features.Remove(featureId, force: true);
			}
			catch (Exception ex)
			{
				log.Info("Unable to deactivate feature (" + featureId.ToString() + "):" + ex.ToString());
				throw;
			}
		}
	}

	internal static void PropagateContentTypeUpdates(SPLog log, SPContentType siteContentType, SPList list, params Guid[] fieldIds)
	{
		SPContentType sPContentType = list.ContentTypes[siteContentType.Name];
		foreach (Guid guid in fieldIds)
		{
			SPField field;
			try
			{
				field = siteContentType.Fields[guid];
			}
			catch (Exception ex)
			{
				log.Info(string.Concat("Unable to upgrade content type (", sPContentType.Name.ToString(), "). The field ", guid, " does not exist in the source content type: ", ex.ToString()));
				throw;
			}
			if (sPContentType.FieldLinks[guid] != null)
			{
				sPContentType.FieldLinks.Delete(guid);
				sPContentType.Update(updateChildren: false);
			}
			sPContentType.FieldLinks.Add(new SPFieldLink(field));
			sPContentType.Update(updateChildren: false);
		}
	}
}
