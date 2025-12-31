using System;
using System.Collections.Generic;
using System.Reflection;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Navigation;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.UserProfiles;

internal abstract class MySiteUpgraderBase : SPFeatureReceiver
{
	private SPLog m_log;

	public SPLog Log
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

	protected static void CheckoutFile(SPFile file)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		if (file.CheckOutType != SPFile.SPCheckOutType.None)
		{
			file.UndoCheckOut();
		}
		file.CheckOut();
	}

	protected static void CheckInFile(SPFile file)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		file.CheckIn(string.Empty);
	}

	protected static void UndoFileCheckout(SPFile file)
	{
		if (file == null)
		{
			throw new ArgumentNullException("file");
		}
		file.UndoCheckOut();
	}

	protected void AddWebPart(SPLimitedWebPartManager manager, string zone, int index, System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		if (manager == null)
		{
			throw new ArgumentNullException("manager");
		}
		if (zone == null)
		{
			throw new ArgumentNullException("zone");
		}
		if (webPart == null)
		{
			throw new ArgumentNullException("webPart");
		}
		Type type = webPart.GetType();
		Log.DebugTag(2455128u, "AddWebPart:: Adding webpart to page: " + type.ToString());
		manager.AddWebPart(webPart, zone, index);
	}

	protected void RemoveWebParts(SPLimitedWebPartManager manager, Type webPartType)
	{
		if (manager == null)
		{
			throw new ArgumentNullException("manager");
		}
		if (webPartType == null)
		{
			throw new ArgumentNullException("webPartType");
		}
		List<System.Web.UI.WebControls.WebParts.WebPart> list = new List<System.Web.UI.WebControls.WebParts.WebPart>();
		foreach (System.Web.UI.WebControls.WebParts.WebPart webPart in manager.WebParts)
		{
			if (IsSameWebPartType(webPartType, webPart.GetType()))
			{
				list.Add(webPart);
			}
		}
		foreach (System.Web.UI.WebControls.WebParts.WebPart item in list)
		{
			Log.DebugTag(2455129u, "RemoveWebParts:: Removing from page: " + item.GetType().ToString());
			manager.DeleteWebPart(item);
		}
	}

	protected static bool HasWebPart(SPLimitedWebPartManager manager, params Type[] webPartTypes)
	{
		if (manager == null)
		{
			throw new ArgumentNullException("manager");
		}
		foreach (System.Web.UI.WebControls.WebParts.WebPart webPart in manager.WebParts)
		{
			Type type = webPart.GetType();
			foreach (Type type2 in webPartTypes)
			{
				if (IsSameWebPartType(type2, type))
				{
					return true;
				}
			}
		}
		return false;
	}

	protected static bool IsSameWebPartType(Type type1, Type type2)
	{
		if (type1 == null)
		{
			throw new ArgumentNullException("type1");
		}
		if (type2 == null)
		{
			throw new ArgumentNullException("type2");
		}
		if (string.Compare(type1.FullName, type2.FullName, StringComparison.Ordinal) == 0)
		{
			AssemblyName assemblyName = new AssemblyName(type1.Assembly.FullName);
			assemblyName.Version = null;
			AssemblyName assemblyName2 = new AssemblyName(type2.Assembly.FullName);
			assemblyName2.Version = null;
			if (string.Compare(assemblyName.ToString(), assemblyName2.ToString(), StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	protected void ReactivateFeature(SPFeatureCollection features, Guid featureId, bool addIfMissing)
	{
		UpgradeUtility.ReactivateFeature(Log, features, featureId, addIfMissing);
	}

	protected void DeactivateFeature(SPFeatureCollection features, Guid featureId)
	{
		UpgradeUtility.DeactivateFeature(Log, features, featureId);
	}

	protected static SPNavigationNode TryGetQuickLaunchNodeById(SPNavigation nav, int id)
	{
		try
		{
			return nav.GetNodeById(id);
		}
		catch
		{
			return null;
		}
	}
}
