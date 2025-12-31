using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.AnalysisServices.AdomdClient;
using Microsoft.BusinessData.Infrastructure.SecureStore;
using Microsoft.Office.SecureStoreService.Server;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class AnalysisServicesFilterValuesPickerUI : FilterValuesPickerUI<AnalysisServicesFilterValuesPickerContext>
{
	private const int MaxTreeChildren = 1000;

	private HierarchyTree tree;

	private CubeDef cachedCube;

	private KPIConsts.ODCData cachedConnectionInfo;

	private CubeDef Cube
	{
		get
		{
			EnsureCube();
			return cachedCube;
		}
	}

	public override string GetSelectionScriptReference()
	{
		EnsureChildControls();
		string script = "\r\nfunction GetEncodedHierarchyTreeSelection(tree)\r\n{\r\n    tree.optimizeCheckState();\r\n\r\n    var s='';\r\n    var nodes=tree.getCheckedNodes();\r\n\r\n    if(nodes != null && nodes.length == 1 && nodes[0].type == 'All')\r\n    {\r\n        nodes = tree.rootNodes();\r\n    }\r\n\r\n    var first=true;\r\n    for(var i=0; nodes !=null && i<nodes.length; i++)\r\n    {\r\n        if(nodes[i].type == 'All') continue;\r\n        if(!first) s+= '&';\r\n        first=false;\r\n        s += escapeProperly(nodes[i].value) + '=' + escapeProperly(nodes[i].text);\r\n    }\r\n\r\n    return escapeProperly(s);\r\n}";
		SPPageContentManager.RegisterClientScriptBlock(base.Page, GetType(), "GetEncodedHierarchyTreeSelection", script);
		return "GetEncodedHierarchyTreeSelection(" + tree.ClientTreeName + ")";
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		HierarchyTree hierarchyTree = new HierarchyTree();
		hierarchyTree.ID = "DimensionTree";
		hierarchyTree.TreeNodePopulate += tree_TreeNodePopulate;
		tree = hierarchyTree;
		Controls.Add(tree);
		base.CreateChildControls();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		PopulateUIWithExceptionHandling();
	}

	private void tree_TreeNodePopulate(object sender, TreeNodeEventArgs e)
	{
		TreeNode node = e.Node;
		string uniqueName = SPHttpUtility.HtmlDecode(node.Value);
		Member member = Cube.GetSchemaObject(SchemaObjectType.ObjectTypeMember, uniqueName) as Member;
		checked
		{
			if (member != null)
			{
				int index = 0;
				MemberCollection.Enumerator enumerator = member.GetChildren(0L, 1000L).GetEnumerator();
				while (enumerator.MoveNext())
				{
					Member current = enumerator.Current;
					EwrTreeNode ewrTreeNode = new EwrTreeNode(current.Caption, current.UniqueName, index++, node.Depth + 1, TreeNodeSelectAction.Expand);
					ewrTreeNode.PopulateOnDemand = current.ChildCount > 0;
					ewrTreeNode.Expanded = false;
					node.ChildNodes.Add(ewrTreeNode);
				}
				if (member.ChildCount > 1000)
				{
					AddMaxExceededNode(node, node.Depth + 1, index);
				}
			}
		}
	}

	private static string EncodeAsSet(ICollection<FilterValuePair> members)
	{
		if (members == null || members.Count == 0)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		bool flag = false;
		stringBuilder.Append('{');
		foreach (FilterValuePair member in members)
		{
			if (flag)
			{
				stringBuilder.Append(',');
			}
			flag = true;
			stringBuilder.Append(member.Value);
		}
		stringBuilder.Append('}');
		return stringBuilder.ToString();
	}

	protected override void PopulateUI()
	{
		EwrTreeNode ewrTreeNode = null;
		EnsureChildControls();
		if (tree.Nodes.Count != 0)
		{
			return;
		}
		CubeDef cube = Cube;
		if (cube == null)
		{
			return;
		}
		Dimension dimension = cube.Dimensions.Find(base.Configuration.DimensionName);
		if (dimension == null)
		{
			return;
		}
		Hierarchy hierarchy = dimension.Hierarchies.Find(base.Configuration.HierarchyName);
		if (hierarchy == null)
		{
			return;
		}
		Level level = hierarchy.Levels[0];
		MemberCollection members = level.GetMembers();
		int num = 0;
		checked
		{
			if (members.Count > 1)
			{
				string text = "(" + WCUtil.Text(htmlEncode: false, LocStringId.CategorySecurity_SelectAll_Text) + ")";
				ewrTreeNode = new EwrTreeNode(text, "", num++, 0, TreeNodeSelectAction.None);
				ewrTreeNode.PopulateOnDemand = false;
				ewrTreeNode.Expanded = true;
				ewrTreeNode.NodeType = EwrTreeNode.EwrNodeType.All;
				tree.Nodes.Add(ewrTreeNode);
			}
			MemberCollection.Enumerator enumerator = members.GetEnumerator();
			while (enumerator.MoveNext())
			{
				Member current = enumerator.Current;
				EwrTreeNode ewrTreeNode2 = new EwrTreeNode(current.Caption, current.UniqueName, num++, 0, TreeNodeSelectAction.Expand);
				ewrTreeNode2.PopulateOnDemand = current.ChildCount > 0;
				ewrTreeNode2.Expanded = true;
				ewrTreeNode2.NodeType = EwrTreeNode.EwrNodeType.Simple;
				tree.Nodes.Add(ewrTreeNode2);
			}
			if (PreSelectedItems.Count == 0)
			{
				return;
			}
			string[] array = ((!base.Configuration.EncodesSelectionsAsSet) ? FilterValues.PairsToValues(PreSelectedItems) : ScorecardFilterWebPart.GetSetMembers(EncodeAsSet(PreSelectedItems)));
			string[] array2 = array;
			foreach (string uniqueName in array2)
			{
				try
				{
					Member member = null;
					try
					{
						member = (Member)cube.GetSchemaObject(SchemaObjectType.ObjectTypeMember, uniqueName);
					}
					catch (ArgumentException)
					{
						member = null;
					}
					if (member != null)
					{
						EnsureMemberSelected(tree, member);
					}
				}
				catch (AdomdException)
				{
				}
			}
			if (ewrTreeNode == null)
			{
				return;
			}
			bool flag = true;
			foreach (EwrTreeNode node in tree.Nodes)
			{
				if (node != ewrTreeNode && node.EwrChecked != EwrTreeNode.EwrNodeCheckState.Checked)
				{
					flag = false;
					break;
				}
			}
			if (flag)
			{
				ewrTreeNode.EwrChecked = EwrTreeNode.EwrNodeCheckState.Checked;
			}
		}
	}

	private static void AddMaxExceededNode(TreeNode parentNode, int depth, int index)
	{
		EwrTreeNode ewrTreeNode = new EwrTreeNode(StringResourceManager.GetString(LocStringId.ASFilter_MaxChildrenExceededText), index, depth);
		ewrTreeNode.NodeType = EwrTreeNode.EwrNodeType.Simple;
		ewrTreeNode.PopulateOnDemand = false;
		ewrTreeNode.Value = "ASFilter_MaxExceeded";
		ewrTreeNode.ShowCheckBox = false;
		parentNode.ChildNodes.Add(ewrTreeNode);
	}

	private void EnsureCube()
	{
		if (cachedCube == null)
		{
			cachedConnectionInfo = KPIHelper.GetODCData(base.Configuration.OdcFile);
			KPIHelper.OpenConnectionAndCube(cachedConnectionInfo, out var _, out cachedCube, remapSsoCredsExceptions: false);
		}
	}

	private static void EnsureMemberSelected(HierarchyTree tree, Member member)
	{
		EnsureNodeWithParentAndSiblings(tree, member);
		string value = SPHttpUtility.HtmlEncode(member.UniqueName);
		EwrTreeNode ewrTreeNode = tree.FindNode(value);
		if (ewrTreeNode != null)
		{
			ewrTreeNode.EwrChecked = EwrTreeNode.EwrNodeCheckState.Checked;
		}
	}

	private static void EnsureNodeWithParentAndSiblings(HierarchyTree tree, Member member)
	{
		string value = SPHttpUtility.HtmlEncode(member.UniqueName);
		if (tree.FindNode(value) != null)
		{
			return;
		}
		Member parent = member.Parent;
		if (parent == null)
		{
			return;
		}
		string value2 = SPHttpUtility.HtmlEncode(parent.UniqueName);
		if (tree.FindNode(value2) == null)
		{
			EnsureNodeWithParentAndSiblings(tree, parent);
		}
		EwrTreeNode ewrTreeNode = tree.FindNode(value2);
		if (ewrTreeNode != null)
		{
			int num = 0;
			MemberCollection.Enumerator enumerator = parent.GetChildren(0L, 1000L).GetEnumerator();
			while (enumerator.MoveNext())
			{
				Member current = enumerator.Current;
				EwrTreeNode ewrTreeNode2 = checked(new EwrTreeNode(current.Caption, current.UniqueName, num++, ewrTreeNode.Depth + 1, TreeNodeSelectAction.Expand));
				ewrTreeNode2.PopulateOnDemand = current.ChildCount > 0;
				ewrTreeNode.ChildNodes.Add(ewrTreeNode2);
			}
			ewrTreeNode.PopulateOnDemand = false;
			ewrTreeNode.Expanded = true;
		}
	}

	protected override bool HandlePopulateUIExceptionDuringRender(HtmlTextWriter writer, Exception populateUIException)
	{
		bool flag = false;
		flag = base.HandlePopulateUIExceptionDuringRender(writer, populateUIException);
		Uri uri = null;
		string text = null;
		SecureStoreCredentialsNotFoundException ex = populateUIException as SecureStoreCredentialsNotFoundException;
		if (ex == null && populateUIException.InnerException != null)
		{
			ex = populateUIException.InnerException as SecureStoreCredentialsNotFoundException;
		}
		if (ex != null)
		{
			uri = ex.CredentialManagementUrl;
			text = ex.TargetApplicationId;
		}
		else if (cachedConnectionInfo != null && cachedConnectionInfo.CredentialsMethod.Equals("Stored", StringComparison.OrdinalIgnoreCase))
		{
			text = cachedConnectionInfo.SSOID;
			try
			{
				if (SecureStoreProviderFactory.Create() is ISecureStoreProviderExtended secureStoreProviderExtended)
				{
					ITargetApplicationDefinition targetApplication = secureStoreProviderExtended.GetTargetApplication(text);
					if (targetApplication != null)
					{
						uri = targetApplication.CredentialManagementUrl;
					}
				}
			}
			catch
			{
				uri = null;
			}
		}
		if (uri != null && text != null)
		{
			writer.WriteBreak();
			string value = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.Filters_SsoCredsLinkInDialogFormat), new object[2] { uri, text });
			writer.Write(value);
			flag = true;
		}
		return flag;
	}
}
