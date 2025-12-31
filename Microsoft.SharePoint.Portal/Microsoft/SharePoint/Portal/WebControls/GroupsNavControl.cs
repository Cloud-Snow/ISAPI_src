using System;
using System.Web.UI;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public class GroupsNavControl : UserControl
{
	public string ContainerId { get; set; }

	public bool IsShownOnlyForSelf { get; set; }

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupsMDSOff) && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.GroupsNavInOneDrive))
		{
			Controls.Add(new PageRenderMode
			{
				RenderModeType = PageRenderModeType.Standard
			});
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (IsShownOnlyForSelf)
		{
			UserProfile pageProfile = ProfilePropertyLoader.GetPageProfile(Page);
			if (pageProfile == null || !pageProfile.IsSelf)
			{
				Visible = false;
				return;
			}
		}
		ScriptLink.RegisterOnDemand(this, Page, "group.js", localizable: false);
		string text = "function RenderGroupsNav() {\r\n                EnsureScript(\r\n                    'group.js',\r\n                    typeof(SP.UI.Group),\r\n                    function() {\r\n                        {\r\n                            var groupsNav = new SP.UI.Group.GroupsNav('" + ContainerId + "');\r\n                            groupsNav.getGroups();\r\n                        }\r\n                    }\r\n                );}";
		string text2 = "\r\n                if (typeof(_spBodyOnLoadCalled) == 'undefined' || _spBodyOnLoadCalled)\r\n                {\r\n                    window.setTimeout(RenderGroupsNav, 0);\r\n                }\r\n                else\r\n                {\r\n                    _spBodyOnLoadFunctionNames.push('RenderGroupsNav');\r\n                }";
		SPPageContentManager.RegisterStartupScript(this, typeof(GroupsNavControl), "GroupsNav", text + text2);
	}
}
