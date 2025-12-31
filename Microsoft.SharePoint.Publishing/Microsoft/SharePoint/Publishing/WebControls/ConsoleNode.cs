using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Linq;
using System.Reflection;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the basic structure used for the Console menu. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ConsoleNode
{
	private const string CachedStatesId = "currentAuthoringStates";

	private const string CachedStatesExId = "currentAuthoringStatesEx";

	private const string CachedPermissionsId = "currentPermissions";

	private ConsoleAction action;

	private ConstructorInfo actionConstructor;

	private bool readyToCreateChildNodes;

	private string displayText;

	private ConsoleNodeCollection children;

	private ConsoleNode parent;

	private SPBasePermissions userRights;

	private AuthoringStates requiredStates;

	private List<AuthoringStates> hideStates;

	private string navigateUrl;

	private string imageUrl;

	private string description;

	private string title;

	private string accessKey;

	private int sequence;

	private int menuGroupId;

	private int uiVersion;

	private ConfigMenuOptions configMenu;

	private bool useActionNavigateUrl;

	private bool useActionText;

	private bool useActionImageUrl;

	private bool useActionRightsMask;

	private bool useActionStatesMask;

	private bool isSeparatorImage;

	private bool hideIfDisabled;

	private bool siteRelativeUrl;

	private PermissionMode rightsMode;

	private string myId;

	private string myOriginalId;

	private string changedNodeId;

	private bool enabled;

	private bool visible;

	private Page internalPage;

	private NameValueCollection allAttributes;

	private PermissionContext permissionContext;

	/// <summary>Gets or sets the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object that corresponds to this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object that corresponds to this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</returns>
	public virtual ConsoleAction Action
	{
		get
		{
			if (action == null)
			{
				try
				{
					if (!(ActionConstructor != null))
					{
						return null;
					}
					object obj = ActionConstructor.Invoke(new object[0]);
					action = obj as ConsoleAction;
					if (action == null)
					{
						throw new NotConsoleActionException(obj.GetType().ToString());
					}
					action.ID = Id;
				}
				catch (TypeLoadException ex)
				{
					ULS.SendTraceTag(913274487u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "TypeLoadException thrown: {0}", ex.Message);
					throw new ConsoleActionTypeNonexistentException(Text, ex);
				}
			}
			return action;
		}
		set
		{
			action = value;
		}
	}

	internal ConstructorInfo ActionConstructor
	{
		get
		{
			return actionConstructor;
		}
		set
		{
			actionConstructor = value;
		}
	}

	internal bool ReadyToCreateChildNodes
	{
		get
		{
			return readyToCreateChildNodes;
		}
		set
		{
			readyToCreateChildNodes = value;
		}
	}

	/// <summary>Gets or sets the rights required for this user to see this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> object's rights mask representing the required rights.This value overrides that of a referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> when the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.UseActionStatesMask" /> property is set to false.</returns>
	public virtual SPBasePermissions UserRights
	{
		get
		{
			return userRights;
		}
		set
		{
			userRights = value;
		}
	}

	/// <summary>Gets or sets the context in which to evaluate the permissions of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The PermissionContext representing the context in which the permissions should be evaluated.</returns>
	public virtual PermissionContext PermissionContext
	{
		get
		{
			return permissionContext;
		}
		set
		{
			permissionContext = value;
		}
	}

	/// <summary>Gets or sets the states required to enable this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object in the current context.</summary>
	/// <returns>The states required for this action to be available.</returns>
	public virtual AuthoringStates RequiredStates
	{
		get
		{
			return requiredStates;
		}
		set
		{
			requiredStates = value;
		}
	}

	/// <summary>Gets or sets the place where this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object appears in the node order.</summary>
	/// <returns>An integer representing where this ConsoleNode should appear in the node order.</returns>
	public virtual int Sequence
	{
		get
		{
			return sequence;
		}
		set
		{
			sequence = value;
		}
	}

	public virtual int UIVersion
	{
		get
		{
			return uiVersion;
		}
		set
		{
			uiVersion = value;
		}
	}

	/// <summary>Gets or sets the group identifier (ID) in which this item should be displayed.</summary>
	/// <returns>An integer representing which group should contain this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</returns>
	public virtual int MenuGroupId
	{
		get
		{
			return menuGroupId;
		}
		set
		{
			menuGroupId = value;
		}
	}

	/// <summary>Gets or sets how this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object is used with the existing hierarchy.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConfigMenuOptions" /> property value representing the meaning of this ConsoleNode object in the context of the existing hierarchy.</returns>
	public virtual ConfigMenuOptions ConfigMenu
	{
		get
		{
			return configMenu;
		}
		set
		{
			configMenu = value;
		}
	}

	/// <summary>Gets or sets the states for which this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object should be hidden.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> object value representing what states should be set to true for this action to be hidden.</returns>
	public virtual List<AuthoringStates> HideStates
	{
		get
		{
			return hideStates;
		}
		set
		{
			hideStates = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object should use its own display text or that of a referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>A Boolean value representing whether the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction.DisplayText" /> property of the referenced ConsoleAction should be used in place of the Text property of this ConsoleNode.</returns>
	public bool UseActionText
	{
		get
		{
			return useActionText;
		}
		set
		{
			useActionText = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> should use its own <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.NavigateUrl" /> property or that of the referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>A Boolean value representing whether the NavigateUrl property of the referenced ConsoleAction should be used in place of the same property of this ConsoleNode.</returns>
	public bool UseActionNavigateUrl
	{
		get
		{
			return useActionNavigateUrl;
		}
		set
		{
			useActionNavigateUrl = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object should use its own <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.ImageUrl" /> property or that of the referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>A Boolean value representing whether the ImageUrl property of the referenced ConsoleAction should be used in place of the same property of this ConsoleNode.</returns>
	public bool UseActionImageUrl
	{
		get
		{
			return useActionImageUrl;
		}
		set
		{
			useActionImageUrl = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> should use its own <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.UserRights" /> property or that of the referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>A Boolean value representing whether the UserRights property of the referenced ConsoleAction should be used in place of the same property of this ConsoleNode.</returns>
	public bool UseActionRightsMask
	{
		get
		{
			return useActionRightsMask;
		}
		set
		{
			useActionRightsMask = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> should use its own <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.RequiredStates" /> property or those of the referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> object.</summary>
	/// <returns>A Boolean value that indicates whether the RequiredStates property of the referenced ConsoleAction should be used in place of the same property in the ConsoleNode.</returns>
	public bool UseActionStatesMask
	{
		get
		{
			return useActionStatesMask;
		}
		set
		{
			useActionStatesMask = value;
		}
	}

	/// <summary>Gets or sets whether to interpret the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.NavigateUrl" /> property as relative to the current <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</summary>
	/// <returns>A Boolean value indicating whether the NavigateUrl property should be interpreted as relative to the current SPWeb.</returns>
	public bool IsSiteRelative
	{
		get
		{
			return siteRelativeUrl;
		}
		set
		{
			siteRelativeUrl = value;
		}
	}

	/// <summary>Gets or sets whether all or any <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.UserRights" /> properties must be satisfied.</summary>
	/// <returns>A <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.PermissionContext" /> representing whether all or any rights must be satisfied. </returns>
	public PermissionMode RightsMode
	{
		get
		{
			return rightsMode;
		}
		set
		{
			rightsMode = value;
		}
	}

	/// <summary>Gets or sets the identifier (ID) of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>A string that represents the unique ID of this ConsoleNode.</returns>
	public string Id
	{
		get
		{
			return myId;
		}
		set
		{
			myId = value;
		}
	}

	/// <summary>Gets or sets the original identifier (ID) of this ConsoleNode before an associated action modifies it.</summary>
	/// <returns>A string representing the original ID of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object before it is modified.</returns>
	public string OriginalId
	{
		get
		{
			return myOriginalId;
		}
		set
		{
			myOriginalId = value;
		}
	}

	/// <summary>Gets or sets the identifier (ID) of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object being replaced, modified, or deleted.</summary>
	/// <returns>A string representing the original ID of a ConsoleNode object.</returns>
	public string ChangedNodeId
	{
		get
		{
			return changedNodeId;
		}
		set
		{
			changedNodeId = value;
		}
	}

	/// <summary>Gets or sets the access key of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The access key of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</returns>
	public string AccessKey
	{
		get
		{
			return accessKey;
		}
		set
		{
			accessKey = value;
		}
	}

	/// <summary>Gets or sets the title of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>A string representing the title associated with this ConsoleNode.</returns>
	public string Title
	{
		get
		{
			return title;
		}
		set
		{
			title = value;
		}
	}

	/// <summary>Gets or sets a string containing text that describes this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>A string containing text that describes this ConsoleNode.</returns>
	public string Description
	{
		get
		{
			if (Action != null && UseActionText)
			{
				return Action.Description;
			}
			if (description != null)
			{
				return description;
			}
			return string.Empty;
		}
		set
		{
			description = value;
		}
	}

	public string DisplayText
	{
		get
		{
			if (Action != null && UseActionText)
			{
				return Action.DisplayText;
			}
			if (displayText != null)
			{
				return displayText;
			}
			return string.Empty;
		}
		set
		{
			displayText = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object is a separator of other items.</summary>
	/// <returns>A Boolean value representing whether this ConsoleNode is a separator.</returns>
	public bool IsSeparatorImage
	{
		get
		{
			return isSeparatorImage;
		}
		set
		{
			isSeparatorImage = value;
		}
	}

	/// <summary>Gets or sets the display text associated with this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The string representing the display text for this ConsoleNode.The text given will be displayed as part of the action in the user interface.This value overrides that of a referenced <see cref="T:Microsoft.SharePoint.Publishing.WebControls.EditingMenuActions.ConsoleAction" /> when the <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.UseActionText" /> property is set to false.</returns>
	public virtual string Text
	{
		get
		{
			if (Action != null && UseActionText)
			{
				return Action.DisplayText;
			}
			if (displayText != null)
			{
				return displayText;
			}
			return string.Empty;
		}
		set
		{
			displayText = value;
		}
	}

	/// <summary>Gets or sets the href value of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>Either a URL for navigation or ECMAScript to be executed when this ConsoleNode is clicked.</returns>
	public virtual string NavigateUrl
	{
		get
		{
			string text;
			if (Action != null && UseActionNavigateUrl)
			{
				text = Action.NavigateUrl;
			}
			else
			{
				text = navigateUrl;
				if (text != null && IsSiteRelative)
				{
					text = SiteAdminUrls.GetServerRelativeWebUrl() + "/" + text.TrimStart('/');
				}
			}
			return text;
		}
		set
		{
			navigateUrl = value;
		}
	}

	/// <summary>Gets or sets the URL of the image shown when this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> is used.</summary>
	/// <returns>The URL of the image that is displayed when this ConsoleNode is used.</returns>
	public virtual string ImageUrl
	{
		get
		{
			if (Action != null && UseActionImageUrl)
			{
				return Action.ImageUrl;
			}
			return imageUrl;
		}
		set
		{
			imageUrl = value;
		}
	}

	/// <summary>Gets a collection of all <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.Attributes" /> properties pertaining to this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>A NameValueCollection of all <see cref="P:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode.Attributes" /> properties pertaining to this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</returns>
	public NameValueCollection Attributes => allAttributes;

	/// <summary>Gets or sets the parent ConsoleNode of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The parent ConsoleNode, or null if this is the root.</returns>
	public ConsoleNode ParentNode
	{
		get
		{
			return parent;
		}
		set
		{
			parent = value;
		}
	}

	/// <summary>Gets or sets the type of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	/// <returns>The type of ConsoleNode.</returns>
	public static string Type => "ConsoleNode";

	/// <summary>Gets a Boolean value that indicates whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object has any child ConsoleNode objects.</summary>
	/// <returns>A Boolean value representing whether this ConsoleNode has one or more child nodes.</returns>
	public bool HasChildNodes => children.Count > 0;

	/// <summary>Gets the collection of ConsoleNode objects that are child objects of this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object.</summary>
	public virtual ConsoleNodeCollection ChildConsoleNodes => children;

	/// <summary>Gets or sets whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object should be enabled for the user.</summary>
	/// <returns>A Boolean value representing whether this ConsoleNode should be enabled or disabled for the current user.</returns>
	public virtual bool Enabled
	{
		get
		{
			return enabled;
		}
		set
		{
			enabled = value;
		}
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> should be displayed to the user.</summary>
	/// <returns>A Boolean value representing whether this ConsoleNode should be visible to the current user.</returns>
	public virtual bool Visible
	{
		get
		{
			if (Action != null)
			{
				return Action.Visible;
			}
			return visible;
		}
		set
		{
			visible = value;
		}
	}

	/// <summary>Gets or sets whether this <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object should be hidden from view when it is disabled.</summary>
	/// <returns>A Boolean value representing whether this ConsoleNode should be hidden if it is disabled.</returns>
	public virtual bool HideIfDisabled
	{
		get
		{
			return hideIfDisabled;
		}
		set
		{
			hideIfDisabled = value;
		}
	}

	internal ConsoleNode ChildlessClone
	{
		get
		{
			ConsoleNode consoleNode = MemberwiseClone() as ConsoleNode;
			consoleNode.children = new ConsoleNodeCollection(consoleNode);
			return consoleNode;
		}
	}

	internal Page Page
	{
		get
		{
			return internalPage;
		}
		set
		{
			internalPage = value;
			if (Action != null)
			{
				Action.Page = value;
			}
		}
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object with the specified ConsoleNode as its no parent.</summary>
	public ConsoleNode()
	{
		parent = null;
		initializeObject();
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object that has a parent node.</summary>
	/// <param name="nodeParent">The parent of this ConsoleNode.</param>
	public ConsoleNode(ConsoleNode nodeParent)
	{
		parent = nodeParent;
		initializeObject();
	}

	private void initializeObject()
	{
		displayText = string.Empty;
		accessKey = string.Empty;
		title = string.Empty;
		navigateUrl = string.Empty;
		imageUrl = string.Empty;
		sequence = 0;
		uiVersion = 0;
		configMenu = ConfigMenuOptions.Add;
		children = new ConsoleNodeCollection(this);
		useActionText = true;
		useActionNavigateUrl = true;
		useActionImageUrl = true;
		useActionRightsMask = true;
		useActionStatesMask = true;
		siteRelativeUrl = false;
		allAttributes = new NameValueCollection();
		userRights = SPBasePermissions.FullMask;
		requiredStates = AuthoringStates.EmptyMask;
		hideStates = new List<AuthoringStates> { AuthoringStates.FullMask };
		rightsMode = PermissionMode.All;
		isSeparatorImage = false;
		myId = string.Empty;
		myOriginalId = string.Empty;
		changedNodeId = string.Empty;
		enabled = true;
		visible = true;
		readyToCreateChildNodes = false;
		permissionContext = PermissionContext.CurrentItem;
	}

	/// <summary>Determines whether the current user has rights to view this ConsoleNode object.</summary>
	/// <returns>A Boolean value representing whether this ConsoleNode should be available to the current user.</returns>
	public virtual bool UserHasRights()
	{
		CombinedBasePermissions combinedBasePermissions = CurrentPermissions();
		SPBasePermissions userPermissions = SPBasePermissions.EmptyMask;
		if (permissionContext == PermissionContext.CurrentItem)
		{
			userPermissions = combinedBasePermissions.ListItemPermissions;
		}
		else if (permissionContext == PermissionContext.CurrentList)
		{
			userPermissions = combinedBasePermissions.ListPermissions;
		}
		else if (permissionContext == PermissionContext.CurrentSite)
		{
			userPermissions = combinedBasePermissions.SitePermissions;
		}
		else if (permissionContext == PermissionContext.RootSite)
		{
			userPermissions = combinedBasePermissions.RootSitePermissions;
		}
		if (Action != null && UseActionRightsMask)
		{
			return UserHasRightsBasedOnEffectiveBasePermissions(Action.UserRights, userPermissions, RightsMode);
		}
		return UserHasRightsBasedOnEffectiveBasePermissions(UserRights, userPermissions, RightsMode);
	}

	/// <summary>Specifies whether the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleNode" /> object should be enabled or disabled without being restricted to what is defined in the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.AuthoringStates" /> enumeration.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> rights mask representing the required rights.</returns>
	/// <param name="currentState">A bitmask of AuthoringStates representing the current state of the page.</param>
	public virtual bool IsCurrentlyEnabled(AuthoringStates currentState)
	{
		if (Action != null && useActionStatesMask)
		{
			return Action.IsCurrentlyEnabled(currentState);
		}
		return IsValidStateForNode(RequiredStates, currentState);
	}

	internal bool IsSpecificallyHidden(AuthoringStates currentState)
	{
		return HideStates.Aggregate(seed: false, (bool firstPredicate, AuthoringStates hideState) => firstPredicate || IsValidStateForNode(hideState, currentState));
	}

	internal static ConsoleNode TrimNodeForSecurity(Control thisControl, ConsoleNode treeNode)
	{
		ConsoleNode consoleNode = null;
		if (treeNode.ConfigMenu == ConfigMenuOptions.Modify || treeNode.ConfigMenu == ConfigMenuOptions.Delete || treeNode.UserHasRights())
		{
			treeNode.Page = thisControl.Page;
			consoleNode = treeNode.ChildlessClone;
			ConsoleNodeCollection childConsoleNodes = treeNode.ChildConsoleNodes;
			{
				foreach (ConsoleNode item in childConsoleNodes)
				{
					ConsoleNode consoleNode2 = TrimNodeForSecurity(thisControl, item);
					if (consoleNode2 != null)
					{
						consoleNode.ChildConsoleNodes.Add(consoleNode2);
					}
				}
				return consoleNode;
			}
		}
		return null;
	}

	internal static bool IsValidStateForNode(AuthoringStates requiredState, AuthoringStates currentState)
	{
		return (requiredState & currentState) == requiredState;
	}

	internal static bool UserHasRightsBasedOnEffectiveBasePermissions(SPBasePermissions requiredPermissions, SPBasePermissions userPermissions, PermissionMode userPermissionMode)
	{
		if (userPermissionMode == PermissionMode.All)
		{
			return (requiredPermissions & userPermissions) == requiredPermissions;
		}
		SPBasePermissions[] array = ExpandedPermissions(requiredPermissions);
		SPBasePermissions[] array2 = array;
		foreach (SPBasePermissions sPBasePermissions in array2)
		{
			if ((sPBasePermissions & userPermissions) == sPBasePermissions)
			{
				return true;
			}
		}
		return false;
	}

	internal static SPBasePermissions[] ExpandedPermissions(SPBasePermissions permissions)
	{
		List<SPBasePermissions> list = new List<SPBasePermissions>();
		for (SPBasePermissions sPBasePermissions = SPBasePermissions.ViewListItems; sPBasePermissions != SPBasePermissions.EmptyMask; sPBasePermissions = (SPBasePermissions)((ulong)sPBasePermissions << 1))
		{
			if ((permissions & sPBasePermissions) != 0)
			{
				list.Add(sPBasePermissions);
			}
		}
		return list.ToArray();
	}

	internal static CombinedBasePermissions CurrentPermissions()
	{
		HttpContext current = HttpContext.Current;
		if (current.Items["currentPermissions"] != null)
		{
			return (CombinedBasePermissions)current.Items["currentPermissions"];
		}
		CombinedBasePermissions combinedBasePermissions = new CombinedBasePermissions();
		current.Items["currentPermissions"] = combinedBasePermissions;
		return combinedBasePermissions;
	}

	internal static AuthoringStates CurrentState(Page currentPage)
	{
		return CurrentState(currentPage, cacheResult: true);
	}

	internal static AuthoringStates CurrentState(Page currentPage, bool cacheResult)
	{
		HttpContext current = HttpContext.Current;
		if (current.Items["currentAuthoringStates"] != null)
		{
			return (AuthoringStates)current.Items["currentAuthoringStates"];
		}
		AuthoringStates authoringStates = AuthoringStates.EmptyMask;
		using (new SPMonitoredScope("ConsoleNode.CurrentState", 10u))
		{
			SPContext current2 = SPContext.Current;
			SPControlMode formContextMode = ConsoleUtilities.FormContextMode;
			SPControlMode contextualControlMode = ConsoleUtilities.GetContextualControlMode(currentPage);
			SPWeb web = current2.Web;
			SPList list = current2.List;
			SPUser currentUser = web.CurrentUser;
			CombinedBasePermissions combinedBasePermissions = CurrentPermissions();
			WebPartManager currentWebPartManager = WebPartManager.GetCurrentWebPartManager(currentPage);
			if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.EditListItems) == SPBasePermissions.EditListItems)
			{
				ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
				if (contextualListItemCached != null && contextualListItemCached.IsCheckedOut)
				{
					authoringStates |= AuthoringStates.CheckedOutVersionExistsTrue;
					try
					{
						if (currentUser == null || contextualListItemCached.CheckedOutByUserId != currentUser.ID)
						{
							authoringStates |= AuthoringStates.IsCheckedOutToOtherUserTrue;
						}
					}
					catch (SPException)
					{
						ULS.SendTraceTag(1667315257u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ConsoleNode: Page {0} is checked out to a deleted user.", CommonUtilities.CurrentUri);
						authoringStates |= AuthoringStates.IsCheckedOutToOtherUserTrue;
					}
				}
				else
				{
					authoringStates |= AuthoringStates.CheckedOutVersionExistsFalse;
					authoringStates |= AuthoringStates.IsCheckedOutToOtherUserFalse;
				}
			}
			if (SPContext.Current.ListItem != null && (combinedBasePermissions.ListItemPermissions & SPBasePermissions.EditListItems) == SPBasePermissions.EditListItems && (combinedBasePermissions.ListItemPermissions & SPBasePermissions.ViewVersions) == SPBasePermissions.ViewVersions)
			{
				ICachedListItem contextualListItemCached2 = ConsoleUtilities.ContextualListItemCached;
				if (contextualListItemCached2 != null)
				{
					authoringStates = ((!contextualListItemCached2.HasMajorVersion && !contextualListItemCached2.HasMinorVersion && contextualListItemCached2.FileUIVersion <= 1) ? (authoringStates | AuthoringStates.CheckedInVersionExistsFalse) : (authoringStates | AuthoringStates.CheckedInVersionExistsTrue));
				}
			}
			bool flag = false;
			if ((combinedBasePermissions.ListItemPermissions & SPBasePermissions.EditListItems) == SPBasePermissions.EditListItems || SPContext.Current.FileLevel == SPFileLevel.Checkout || (list != null && list.DoesUserHavePermissions(SPBasePermissions.EditListItems) && list.DoesUserHavePermissions(SPBasePermissions.ManageLists)))
			{
				CachedWorkflow cachedWorkflow = null;
				ICachedListItem contextualListItemCached3 = ConsoleUtilities.ContextualListItemCached;
				ICachedPage cachedPage = contextualListItemCached3 as ICachedPage;
				if (contextualListItemCached3 != null)
				{
					SPModerationStatusType sPModerationStatusType = (SPModerationStatusType)CachedListItemUtils.GetValueAsEnum(contextualListItemCached3, SPBuiltInFieldId._ModerationStatus, typeof(SPModerationStatusType), SPModerationStatusType.Draft);
					authoringStates = ((sPModerationStatusType != SPModerationStatusType.Scheduled) ? (authoringStates | AuthoringStates.IsScheduledStatusFalse) : (authoringStates | AuthoringStates.IsScheduledStatusTrue));
					if (contextualListItemCached3 != null && WorkflowUtilities.IsApprovalWorkflowTaskActiveForUser(contextualListItemCached3))
					{
						authoringStates |= AuthoringStates.IsApprovalWorkflowTaskActiveForUserTrue;
					}
					List<ICachedWorkflowTask> currentUserWorkflowTasks = WorkflowUtilities.GetCurrentUserWorkflowTasks(contextualListItemCached3);
					int count = currentUserWorkflowTasks.Count;
					if (count > 0)
					{
						authoringStates |= AuthoringStates.UserWorkflowTaskExistsTrue;
					}
					authoringStates = ((contextualListItemCached3.Workflows.Count <= 0) ? (authoringStates | AuthoringStates.ActiveWorkflowsExistFalse) : (authoringStates | AuthoringStates.ActiveWorkflowsExistTrue));
					authoringStates = ((!WorkflowUtilities.IsDefaultApprovalWorkflowConfigured(contextualListItemCached3)) ? (authoringStates | AuthoringStates.IsApprovalWorkflowConfiguredFalse) : (authoringStates | AuthoringStates.IsApprovalWorkflowConfiguredTrue));
					cachedWorkflow = WorkflowUtilities.GetRunningDefaultApprovalWorkflow(contextualListItemCached3);
					if (cachedWorkflow != null)
					{
						flag = true;
					}
					else
					{
						authoringStates |= AuthoringStates.IsApprovalWorkflowRunningFalse;
						flag = false;
					}
					if (cachedWorkflow != null && list != null && currentUser != null && list.DoesUserHavePermissions(SPBasePermissions.EditListItems) && (list.DoesUserHavePermissions(SPBasePermissions.ManageLists) || cachedWorkflow.Author == currentUser.ID))
					{
						authoringStates |= AuthoringStates.IsApprovalWorkflowCancelEnabledTrue;
					}
					bool flag2 = false;
					if (contextualListItemCached3 != null && contextualListItemCached3.ModerationStatusHasValue && contextualListItemCached3.ModerationStatus == SPModerationStatusType.Pending)
					{
						authoringStates |= AuthoringStates.IsPendingApprovalTrue;
						flag2 = true;
					}
					else
					{
						authoringStates |= AuthoringStates.IsPendingApprovalFalse;
						flag2 = false;
					}
					if (flag || flag2)
					{
						authoringStates |= AuthoringStates.IsItemWaitingForApprovalTrue;
					}
					if (formContextMode == SPControlMode.Edit)
					{
						authoringStates |= AuthoringStates.InEditModeTrue;
						authoringStates = ((!currentPage.IsPostBack || !(ConsoleContext.AuthoringItemVersion != ConsoleContext.CurrentItemVersion)) ? (authoringStates | AuthoringStates.SaveConflictExistsFalse) : (authoringStates | AuthoringStates.SaveConflictExistsTrue));
					}
					else
					{
						authoringStates |= AuthoringStates.InEditModeFalse;
						authoringStates |= AuthoringStates.SaveConflictExistsFalse;
					}
					try
					{
						authoringStates = ((cachedPage == null || !(cachedPage.EndDate < ConsoleUtilities.CorrectDate(DateTime.Now))) ? (authoringStates | AuthoringStates.PageIsExpiredFalse) : (authoringStates | AuthoringStates.PageIsExpiredTrue));
					}
					catch (ArgumentException)
					{
						ULS.SendTraceTag(1668050231u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ConsoleNode: Failed to acquire end date of page {0}", CommonUtilities.CurrentUri);
						authoringStates |= AuthoringStates.PageIsExpiredFalse;
					}
					if (!contextualListItemCached3.HasFile)
					{
						authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserFalse;
						authoringStates |= AuthoringStates.IsCheckedOutToOtherUserFalse;
						authoringStates |= AuthoringStates.IsMinorVersionFalse;
						authoringStates |= AuthoringStates.IsMajorVersionFalse;
					}
					else if (contextualListItemCached3.Level == SPFileLevel.Checkout)
					{
						authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserTrue;
						authoringStates |= AuthoringStates.IsCheckedOutToOtherUserFalse;
						authoringStates |= AuthoringStates.IsMinorVersionFalse;
						authoringStates |= AuthoringStates.IsMajorVersionFalse;
					}
					else if (contextualListItemCached3.Level == SPFileLevel.Draft)
					{
						authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserFalse;
						authoringStates |= AuthoringStates.IsMinorVersionTrue;
						authoringStates |= AuthoringStates.IsMajorVersionFalse;
					}
					else if (contextualListItemCached3.Level == SPFileLevel.Published)
					{
						authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserFalse;
						authoringStates |= AuthoringStates.IsMajorVersionTrue;
						authoringStates |= AuthoringStates.IsMinorVersionFalse;
					}
				}
				else
				{
					authoringStates |= AuthoringStates.IsApprovalWorkflowTaskActiveForUserFalse;
					authoringStates |= AuthoringStates.ActiveWorkflowsExistFalse;
					authoringStates |= AuthoringStates.IsApprovalWorkflowConfiguredFalse;
					authoringStates |= AuthoringStates.IsApprovalWorkflowRunningFalse;
					authoringStates |= AuthoringStates.InEditModeFalse;
					authoringStates |= AuthoringStates.SaveConflictExistsFalse;
					authoringStates |= AuthoringStates.IsPendingApprovalFalse;
					authoringStates |= AuthoringStates.PageIsExpiredFalse;
				}
			}
			else
			{
				authoringStates |= AuthoringStates.IsApprovalWorkflowTaskActiveForUserFalse;
				authoringStates |= AuthoringStates.ActiveWorkflowsExistFalse;
				authoringStates |= AuthoringStates.IsApprovalWorkflowConfiguredFalse;
				authoringStates |= AuthoringStates.IsApprovalWorkflowRunningFalse;
				authoringStates |= AuthoringStates.InEditModeFalse;
				authoringStates |= AuthoringStates.SaveConflictExistsFalse;
				authoringStates |= AuthoringStates.IsPendingApprovalFalse;
				authoringStates |= AuthoringStates.PageIsExpiredFalse;
				if (!SPContext.RenderingFromCurrentMetainfo && (SPContext.Current.ItemId == 0 || SPContext.Current.File == null))
				{
					authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserFalse;
					authoringStates |= AuthoringStates.IsCheckedOutToOtherUserFalse;
					authoringStates |= AuthoringStates.IsMinorVersionFalse;
					authoringStates |= AuthoringStates.IsMajorVersionFalse;
				}
				else if (SPContext.Current.FileLevel == SPFileLevel.Checkout)
				{
					authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserTrue;
					authoringStates |= AuthoringStates.IsCheckedOutToOtherUserFalse;
					authoringStates |= AuthoringStates.IsMinorVersionFalse;
					authoringStates |= AuthoringStates.IsMajorVersionFalse;
				}
				else if (SPContext.Current.FileLevel == SPFileLevel.Draft)
				{
					authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserFalse;
					authoringStates |= AuthoringStates.IsMinorVersionTrue;
					authoringStates |= AuthoringStates.IsMajorVersionFalse;
				}
				else if (SPContext.Current.FileLevel == SPFileLevel.Published)
				{
					authoringStates |= AuthoringStates.IsCheckedOutToCurrentUserFalse;
					authoringStates |= AuthoringStates.IsMajorVersionTrue;
					authoringStates |= AuthoringStates.IsMinorVersionFalse;
				}
			}
			authoringStates = ((contextualControlMode != SPControlMode.Edit) ? (authoringStates | AuthoringStates.InWebPartDesignModeFalse) : (authoringStates | AuthoringStates.InWebPartDesignModeTrue));
			authoringStates = ((!ConsoleVisibleUtilities.GetConsoleFullyVisible()) ? (authoringStates | AuthoringStates.EditingMenuDisabled) : (authoringStates | AuthoringStates.EditingMenuEnabled));
			authoringStates = ((SPContext.Current.ItemId == 0 || (!SPContext.RenderingFromCurrentMetainfo && SPContext.Current.File == null)) ? (authoringStates | AuthoringStates.IsDocLibListItemFalse) : (authoringStates | AuthoringStates.IsDocLibListItemTrue));
			authoringStates = ((!ConsoleUtilities.IsFormPage(currentPage)) ? (authoringStates | AuthoringStates.IsFormPageFalse) : (authoringStates | AuthoringStates.IsFormPageTrue));
			authoringStates = ((!PublishingWeb.IsPublishingWeb(web)) ? (authoringStates | AuthoringStates.IsPublishingSiteFalse) : (authoringStates | AuthoringStates.IsPublishingSiteTrue));
			authoringStates = ((SPContext.Current.List == null || !PublishingPage.IsPagesLibrary(SPContext.Current.List)) ? (authoringStates | AuthoringStates.IsPublishingPageFalse) : (authoringStates | AuthoringStates.IsPublishingPageTrue));
			authoringStates = ((currentWebPartManager != null && currentWebPartManager.Personalization.Scope != PersonalizationScope.Shared) ? (authoringStates | AuthoringStates.InPersonalView) : (authoringStates | AuthoringStates.InSharedView));
			authoringStates = ((SPContext.Current.ContextPageInfo == null || !SPContext.Current.ContextPageInfo.IsWebWelcomePage) ? (authoringStates | AuthoringStates.IsDefaultPageFalse) : (authoringStates | AuthoringStates.IsDefaultPageTrue));
			authoringStates = ((!ConsoleUtilities.IsMasterPageGalleryUrlForSite()) ? (authoringStates | AuthoringStates.IsMasterPageGalleryFileFalse) : (authoringStates | AuthoringStates.IsMasterPageGalleryFileTrue));
			bool flag3 = false;
			bool flag4 = false;
			if (currentWebPartManager == null || currentWebPartManager.Zones == null || currentWebPartManager.Zones.Count == 0)
			{
				authoringStates |= AuthoringStates.PageHasCustomizableZonesFalse | AuthoringStates.PageHasPersonalizableZonesFalse;
			}
			else
			{
				foreach (System.Web.UI.WebControls.WebParts.WebPartZone zone in currentWebPartManager.Zones)
				{
					if (zone is Microsoft.SharePoint.WebPartPages.WebPartZone webPartZone2)
					{
						if (webPartZone2.AllowPersonalization)
						{
							flag3 = true;
						}
						if (webPartZone2.AllowCustomization)
						{
							flag4 = true;
						}
					}
				}
				authoringStates = ((!flag3) ? (authoringStates | AuthoringStates.PageHasPersonalizableZonesFalse) : (authoringStates | AuthoringStates.PageHasPersonalizableZonesTrue));
				authoringStates = ((!flag4) ? (authoringStates | AuthoringStates.PageHasCustomizableZonesFalse) : (authoringStates | AuthoringStates.PageHasCustomizableZonesTrue));
			}
			authoringStates = ((list == null || !list.EnableMinorVersions) ? (authoringStates | AuthoringStates.MinorVersionsEnabledFalse) : (authoringStates | AuthoringStates.MinorVersionsEnabledTrue));
			authoringStates = ((list == null || !list.ForceCheckout) ? (authoringStates | AuthoringStates.CheckOutRequiredFalse) : (authoringStates | AuthoringStates.CheckOutRequiredTrue));
			authoringStates = ((list == null || !list.EnableModeration) ? (authoringStates | AuthoringStates.ContentApprovalEnabledFalse) : (authoringStates | AuthoringStates.ContentApprovalEnabledTrue));
			authoringStates = ((current2.FormContext == null || current2.FormContext.FieldControlCollection == null || current2.FormContext.FieldControlCollection.Count == 0) ? (authoringStates | AuthoringStates.PageHasFieldControlsFalse) : (authoringStates | AuthoringStates.PageHasFieldControlsTrue));
			if (list != null && !ScheduledItem.GetIsSchedulingEnabledOnList(list))
			{
				authoringStates |= AuthoringStates.IsSchedulingEnabledFalse;
			}
			if (ConsoleVisibleUtilities.IsRibbonAlwaysShownByDefault(web))
			{
				authoringStates = (AuthoringStates)((ulong)authoringStates | 0x8000000000000000uL);
			}
		}
		if (cacheResult)
		{
			current.Items["currentAuthoringStatesEx"] = CurrentStateEx();
			current.Items["currentAuthoringStates"] = authoringStates;
		}
		return authoringStates;
	}

	internal static AuthoringStatesEx CurrentStateEx()
	{
		HttpContext current = HttpContext.Current;
		if (current.Items["currentAuthoringStatesEx"] != null)
		{
			return (AuthoringStatesEx)current.Items["currentAuthoringStatesEx"];
		}
		AuthoringStatesEx authoringStatesEx = AuthoringStatesEx.EmptyMask;
		using (new SPMonitoredScope("ConsoleNode.CurrentStateEx", 10u))
		{
			SPContext current2 = SPContext.Current;
			SPWeb web = current2.Web;
			bool flag = false;
			if (TaxonomyNavigation.AreFriendlyUrlsEnabledForWeb(web))
			{
				authoringStatesEx |= AuthoringStatesEx.ManagedNavigationEnabledTrue;
				TaxonomyNavigationContext current3 = TaxonomyNavigationContext.Current;
				if (current3 != null)
				{
					authoringStatesEx = (AuthoringStatesEx)((ulong)authoringStatesEx | (ulong)((current3.HasFriendlyUrl || current3.HasCatalogUrl) ? 1 : 2));
					authoringStatesEx = (AuthoringStatesEx)((ulong)authoringStatesEx | (ulong)(current3.HasCatalogUrl ? 4 : 8));
					if (current3.FriendlyUrlTerm != null)
					{
						flag = TaxonomyNavigation.DoesUserHaveNavigationAuthorPermissions(current3.FriendlyUrlTerm.TermSet, web);
					}
				}
				else
				{
					authoringStatesEx |= AuthoringStatesEx.PageAccessedUsingFriendlyUrlFalse;
					authoringStatesEx |= AuthoringStatesEx.IsCatalogUrlPageFalse;
				}
				SPListItem listItem = SPContext.Current.ListItem;
				if (listItem != null)
				{
					IList<NavigationTerm> friendlyUrlsForListItem = TaxonomyNavigation.GetFriendlyUrlsForListItem(listItem, includeInheritedSettings: true);
					authoringStatesEx = ((friendlyUrlsForListItem != null && friendlyUrlsForListItem.Count != 0) ? (authoringStatesEx | AuthoringStatesEx.PageHasFriendlyUrlTrue) : (authoringStatesEx | AuthoringStatesEx.PageHasFriendlyUrlFalse));
				}
				else
				{
					authoringStatesEx |= AuthoringStatesEx.PageHasFriendlyUrlTrue;
				}
			}
			else
			{
				authoringStatesEx |= AuthoringStatesEx.PageHasFriendlyUrlFalse;
				authoringStatesEx |= AuthoringStatesEx.ManagedNavigationEnabledFalse;
				authoringStatesEx |= AuthoringStatesEx.IsCatalogUrlPageFalse;
				authoringStatesEx |= AuthoringStatesEx.PageAccessedUsingFriendlyUrlFalse;
			}
			return (AuthoringStatesEx)((ulong)authoringStatesEx | (ulong)(flag ? 256 : 512));
		}
	}

	internal static void ClearCachedState()
	{
		HttpContext.Current.Items["currentAuthoringStates"] = null;
		HttpContext.Current.Items["currentAuthoringStatesEx"] = null;
	}
}
