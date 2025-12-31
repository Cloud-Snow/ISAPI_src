using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;

/// <summary>Provides a full tree of Web Parts.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ModifyWebPartsNode : ConsoleNode
{
	private bool childrenPopulated;

	/// <summary>Gets or sets the authoring states required to enable this console action.</summary>
	public override AuthoringStates RequiredStates
	{
		get
		{
			return base.RequiredStates;
		}
		set
		{
			base.RequiredStates = value;
		}
	}

	/// <summary>Identifies selected console nodes as child nodes.</summary>
	/// <returns>Specifies all child console nodes.</returns>
	public override ConsoleNodeCollection ChildConsoleNodes
	{
		get
		{
			if (childrenPopulated)
			{
				return base.ChildConsoleNodes;
			}
			EnsureChildNodes();
			return base.ChildConsoleNodes;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object.</summary>
	public ModifyWebPartsNode()
	{
		childrenPopulated = false;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object.</summary>
	/// <param name="node">A <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object that represents the console node that is being modified.</param>
	public ModifyWebPartsNode(ConsoleNode node)
		: base(node)
	{
		childrenPopulated = false;
	}

	private void EnsureChildNodes()
	{
		if (!base.ReadyToCreateChildNodes || !ConsoleNode.IsValidStateForNode(RequiredStates, ConsoleNode.CurrentState(base.Page)))
		{
			return;
		}
		base.ChildConsoleNodes.Clear();
		ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
		ICachedPage pageForCurrentItem = managerForContextSite.ObjectFactory.GetPageForCurrentItem();
		if (pageForCurrentItem == null && ConsoleUtilities.ContextualFile == null)
		{
			return;
		}
		SPWebPartManager sPWebPartManager = WebPartManager.GetCurrentWebPartManager(base.Page) as SPWebPartManager;
		WebPartCollection webPartCollection = sPWebPartManager?.WebParts;
		if (webPartCollection == null)
		{
			return;
		}
		foreach (System.Web.UI.WebControls.WebParts.WebPart item in webPartCollection)
		{
			if (!item.IsClosed && item.Zone != null && (!(item is Microsoft.SharePoint.WebPartPages.WebPart webPart2) || (sPWebPartManager != null && sPWebPartManager.GetPermissions(webPart2) != Permissions.None && webPart2.IsIncluded)))
			{
				AddNewNodeForPart(base.Page, item);
			}
		}
	}

	private void AddNewNodeForPart(Page page, System.Web.UI.WebControls.WebParts.WebPart webPart)
	{
		ConsoleNode consoleNode = new ConsoleNode(this);
		ModifyWebPartAction modifyWebPartAction = new ModifyWebPartAction(webPart);
		modifyWebPartAction.Page = base.Page;
		consoleNode.Action = modifyWebPartAction;
		base.ChildConsoleNodes.Add(consoleNode);
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object is enabled regardless of the restrictions defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>A Boolean value that represents whether to enable the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ModifyWebPartsNode" /> object.If this object can be enabled, the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.RequiredStates" /> property is checked against the current state of the page.</returns>
	/// <param name="currentState">Specifies the bitmask of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> class that represents the current state of the page.</param>
	public override bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		EnsureChildNodes();
		if (base.HasChildNodes)
		{
			return base.IsCurrentlyEnabled(currentState);
		}
		return false;
	}
}
