using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents an application page (sometimes called a "_layouts" page) to which access can be limited to users that possess certain rights. </summary>
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class LayoutsPageBase : UnsecuredLayoutsPageBase
{
	/// <summary>Specifies the event or events at which the rights of the user are checked. </summary>
	[Flags]
	protected enum RightsCheckModes
	{
		/// <summary>Rights are not checked.</summary>
		None = 0,
		/// <summary>Rights are checked at the pre-initialization event.</summary>
		OnPreInit = 1,
		/// <summary>Rights are checked when loading of the page completes.</summary>
		OnLoadComplete = 2
	}

	/// <summary>Specifies the default rights that are needed to access a "_layouts" page. </summary>
	public static readonly SPBasePermissions DefaultLayoutsRights = SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages;

	private SPSecurableObject m_PageTarget;

	private RightsCheckModes m_rightsCheckMode = RightsCheckModes.OnLoadComplete;

	/// <summary>Gets or sets the content page on which the <see cref="T:Microsoft.SharePoint.WebControls.LayoutsPageBase" /> operates. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.ISecurableObject" /> that represents the target content page.</returns>
	protected ISecurableObject PageTarget
	{
		get
		{
			return PageTargetSecurableObject;
		}
		set
		{
			PageTargetSecurableObject = value as SPSecurableObject;
		}
	}

	protected SPSecurableObject PageTargetSecurableObject
	{
		get
		{
			if (m_PageTarget == null)
			{
				m_PageTarget = base.Web;
			}
			return m_PageTarget;
		}
		set
		{
			m_PageTarget = value;
			SPContext.Current.UpdateContextFromTarget(value);
		}
	}

	/// <summary>Gets a value that indicates whether the page requires at least the default set of rights that are required to access "_layouts" pages. </summary>
	/// <returns>true if, at a minimum, a user must have the default rights for "_layouts" pages in order to access the <see cref="T:Microsoft.SharePoint.WebControls.LayoutsPageBase" />; otherwise, false. </returns>
	protected virtual bool RequireDefaultLayoutsRights => true;

	/// <summary>Gets a value that indicates whether only site collection administrators can access the page. </summary>
	/// <returns>true if only site collection administrators can access the page; otherwise, false. </returns>
	protected virtual bool RequireSiteAdministrator => false;

	protected virtual bool SupportsReadOnlySite => true;

	/// <summary>Gets an object that identifies the rights a user must have to access the <see cref="T:Microsoft.SharePoint.WebControls.LayoutsPageBase" /> page. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> object that provides a bitwise itemization of rights. </returns>
	protected virtual SPBasePermissions RightsRequired => DefaultLayoutsRights;

	/// <summary>Gets or sets a value that specifies whether the rights of the user to the page are checked at the <see cref="E:System.Web.UI.Page.LoadComplete" /> event, the <see cref="E:System.Web.UI.Page.PreInit" /> event, both, or neither. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.WebControls.LayoutsPageBase.RightsCheckModes" /> value that specifies when, if at all, the rights of the user are checked.</returns>
	protected RightsCheckModes RightsCheckMode
	{
		get
		{
			return m_rightsCheckMode;
		}
		set
		{
			m_rightsCheckMode = value;
		}
	}

	/// <summary>Represents that method that handles the <see cref="E:System.Web.UI.Control.Load" /> event of the page. </summary>
	/// <param name="e">A <see cref="T:System.EventArgs" /> that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
	}

	/// <summary>Represents that method that handles the <see cref="E:System.Web.UI.Page.PreInit" /> event. </summary>
	/// <param name="e">A <see cref="T:System.EventArgs" /> that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreInit(EventArgs e)
	{
		base.OnPreInit(e);
		if ((RightsCheckMode & RightsCheckModes.OnPreInit) != RightsCheckModes.None)
		{
			CheckRights();
		}
	}

	/// <summary>Represents that method that handles the <see cref="E:System.Web.UI.Page.LoadComplete" /> event. </summary>
	/// <param name="e">A <see cref="T:System.EventArgs" /> that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoadComplete(EventArgs e)
	{
		base.OnLoadComplete(e);
		if ((RightsCheckMode & RightsCheckModes.OnLoadComplete) != RightsCheckModes.None)
		{
			CheckRights();
		}
	}

	/// <summary>Verifies that the current user has the rights that are required to access the <see cref="T:Microsoft.SharePoint.WebControls.LayoutsPageBase" /> page. </summary>
	/// <exception cref="T:System.UnauthorizedAccessException">The current user does not have the required rights.</exception>
	protected void CheckRights()
	{
		bool flag = SPContext.Current.Web.CurrentUser?.IsSiteAuditor ?? false;
		if (!RequireSiteAdministrator && !flag)
		{
			if (PageTarget == null)
			{
				PageTarget = base.Web;
			}
			SPBasePermissions sPBasePermissions = RightsRequired;
			if (RequireDefaultLayoutsRights)
			{
				sPBasePermissions |= DefaultLayoutsRights;
			}
			flag = PageTarget.DoesUserHavePermissions(sPBasePermissions);
		}
		if (flag && !SupportsReadOnlySite && base.Site != null)
		{
			flag = !base.Site.ReadOnly;
		}
		if (!flag)
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	protected void SendResponseForPopUI()
	{
		Context.Response.Write("<script type='text/javascript'>window.frameElement.commitPopup();</script>");
		Context.Response.Flush();
		Context.Response.End();
	}

	/// <summary>Returns a virtual directory URL for the specified image file. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the image file.</returns>
	/// <param name="imageFile">The name of an image file.</param>
	protected static string MakeImageUrl(string imageFile)
	{
		return "/" + SPUtility.ContextLayoutsFolder + "/images/" + imageFile;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.LayoutsPageBase" /> class. </summary>
	public LayoutsPageBase()
	{
	}
}
