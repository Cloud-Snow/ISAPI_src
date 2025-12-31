using System;
using System.Collections.Generic;
using Microsoft.Office.Server.UserProfiles;

namespace Microsoft.SharePoint.Portal.UserProfiles;

internal sealed class MySiteHostPictureLibraryFeatureReceiver : MySiteUpgraderBase
{
	public override void FeatureUpgrading(SPFeatureReceiverProperties properties, string upgradeActionName, IDictionary<string, string> parameters)
	{
		base.Log.InfoTag(2455001u, "Upgrading My Site Picture Library Feature");
		string text;
		if ((text = upgradeActionName) != null && text == "RemoveAllowEveryoneViewItemsFromPictureLib")
		{
			RemoveAllowEveryoneViewItemsFromPictureLib(properties);
		}
		else
		{
			base.Log.ErrorTag(2455002u, "MySiteHostPictureLibrary: Invalid custom upgrade action name");
		}
	}

	private void RemoveAllowEveryoneViewItemsFromPictureLib(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (!(properties.Feature.Parent is SPWeb rootWeb))
		{
			return;
		}
		try
		{
			base.Log.InfoTag(2455003u, "BEGIN MySiteHostPictureLibrary.RemoveAllowEveryoneViewItemsFromPictureLib: Ensuring that AllowEveryoneViewItems is false on User Photos library");
			SPList sPList = UserProfileGlobal.LoadPictureLibrary(rootWeb, ProfileType.User);
			if (sPList.AllowEveryoneViewItems)
			{
				sPList.AllowEveryoneViewItems = false;
				sPList.Update();
				base.Log.InfoTag(2455004u, "MySiteHostPictureLibrary.RemoveAllowEveryoneViewItemsFromPictureLib: Successfully set pictureLibrary.AllowEveryoneViewItems to false");
			}
			else
			{
				base.Log.InfoTag(2455005u, "MySiteHostPictureLibrary.RemoveAllowEveryoneViewItemsFromPictureLib: pictureLibrary.AllowEveryoneViewItems is already set to false; no action needed");
			}
		}
		catch (Exception ex)
		{
			base.Log.ErrorTag(2455006u, "MySiteHostPictureLibrary.RemoveAllowEveryoneViewItemsFromPictureLib: Operation failed [ Exception: " + ex.Message + " ]");
			throw;
		}
		finally
		{
			base.Log.InfoTag(2455007u, "END MySiteHostPictureLibrary.RemoveAllowEveryoneViewItemsFromPictureLib");
		}
	}
}
