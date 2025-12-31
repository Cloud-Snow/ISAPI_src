using System;
using System.Configuration;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.ApplicationRuntime;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
internal sealed class SafeModeConfigurationHandler : IConfigurationSectionHandler
{
	public object Create(object parent, object configContext, XmlNode section)
	{
		bool flag = false;
		SafeModeConfiguration safeModeConfiguration = new SafeModeConfiguration();
		foreach (XmlAttribute attribute in section.Attributes)
		{
			switch (attribute.Name)
			{
			case "AllowPageLevelTrace":
				safeModeConfiguration.AllowPageLevelTrace = ParseBoolean(section.Name, attribute.Name, attribute.Value);
				break;
			case "CallStack":
				safeModeConfiguration.CallStack = ParseBoolean(section.Name, attribute.Name, attribute.Value);
				break;
			case "DirectFileDependencies":
				safeModeConfiguration.DirectFileDependencies = ParseUnsignedInt(section.Name, attribute.Name, attribute.Value);
				break;
			case "MaxControls":
				safeModeConfiguration.MaxControls = ParseUnsignedInt(section.Name, attribute.Name, attribute.Value);
				break;
			case "TotalFileDependencies":
				safeModeConfiguration.TotalFileDependencies = ParseUnsignedInt(section.Name, attribute.Name, attribute.Value);
				break;
			case "ControlCompatMode":
				safeModeConfiguration.ControlCompatMode = ParseBoolean(section.Name, attribute.Name, attribute.Value);
				break;
			default:
				throw new WebPartPageUserException(SPResource.GetString("WebConfigUnknownAttribute", section.Name, attribute.Name));
			}
		}
		foreach (XmlNode childNode in section.ChildNodes)
		{
			if (childNode.NodeType != XmlNodeType.Comment && childNode.NodeType != XmlNodeType.Whitespace)
			{
				if (childNode.NodeType != XmlNodeType.Element || string.Compare(childNode.Name, "PageParserPaths", ignoreCase: false, CultureInfo.InvariantCulture) != 0)
				{
					throw new WebPartPageUserException(SPResource.GetString("WebConfigUnknownChildElement", section.Name, childNode.Name));
				}
				if (flag)
				{
					throw new WebPartPageUserException(SPResource.GetString("WebConfigDuplicateChildElement", section.Name, childNode.Name));
				}
				flag = true;
				AddPageParserPaths(safeModeConfiguration, childNode);
			}
		}
		return safeModeConfiguration;
	}

	private static void AddPageParserPaths(SafeModeConfiguration safeModeConfiguration, XmlNode node)
	{
		foreach (XmlNode childNode in node.ChildNodes)
		{
			if (childNode.NodeType != XmlNodeType.Comment && childNode.NodeType != XmlNodeType.Whitespace)
			{
				if (childNode.NodeType != XmlNodeType.Element || string.Compare(childNode.Name, "PageParserPath", ignoreCase: false, CultureInfo.InvariantCulture) != 0)
				{
					throw new WebPartPageUserException(SPResource.GetString("WebConfigUnknownChildElement", node.Name, childNode.Name));
				}
				PageParserPathNode pageParserPathNode = ParsePageParserPathNode(childNode);
				safeModeConfiguration.AddPageParserPathNode(pageParserPathNode);
			}
		}
	}

	private static PageParserPathNode ParsePageParserPathNode(XmlNode xmlNode)
	{
		PageParserPathNode pageParserPathNode = null;
		string text = null;
		CompilationMode compilationMode = CompilationMode.Never;
		bool flag = false;
		bool allowUnsafeControls = false;
		bool includeSubFolders = false;
		bool includeSubFoldersAttributeSet = false;
		if (xmlNode.ChildNodes.Count > 0)
		{
			throw new WebPartPageUserException(SPResource.GetString("WebConfigChildElementsNotAllowed", xmlNode.Name));
		}
		foreach (XmlAttribute attribute in xmlNode.Attributes)
		{
			switch (attribute.Name)
			{
			case "VirtualPath":
				text = attribute.Value;
				break;
			case "CompilationMode":
				try
				{
					compilationMode = (CompilationMode)Enum.Parse(typeof(CompilationMode), attribute.Value);
				}
				catch
				{
					throw new WebPartPageUserException(SPResource.GetString("WebConfigBadAttributeCompilationMode", xmlNode.Name, attribute.Name, attribute.Value));
				}
				break;
			case "AllowServerSideScript":
				flag = ParseBoolean(xmlNode.Name, attribute.Name, attribute.Value);
				break;
			case "AllowUnsafeControls":
				allowUnsafeControls = ParseBoolean(xmlNode.Name, attribute.Name, attribute.Value);
				break;
			case "IncludeSubFolders":
				includeSubFolders = ParseBoolean(xmlNode.Name, attribute.Name, attribute.Value);
				includeSubFoldersAttributeSet = true;
				break;
			default:
				throw new WebPartPageUserException(SPResource.GetString("WebConfigUnknownAttribute", xmlNode.Name, attribute.Name));
			}
		}
		if (text == null)
		{
			throw new WebPartPageUserException(SPResource.GetString("WebConfigMissingRequiredAttribute", xmlNode.Name, "VirtualPath"));
		}
		if (flag && compilationMode == CompilationMode.Never)
		{
			throw new WebPartPageUserException(SPResource.GetString("PageParserPathInvalidAllowScriptCompilationModeCombo", xmlNode.Name));
		}
		return new PageParserPathNode(text, compilationMode, flag, allowUnsafeControls, includeSubFolders, includeSubFoldersAttributeSet);
	}

	private static bool ParseBoolean(string elementName, string attributeName, string value)
	{
		try
		{
			return bool.Parse(value);
		}
		catch
		{
			throw new WebPartPageUserException(SPResource.GetString("WebConfigBadAttributeBoolean", elementName, attributeName, value));
		}
	}

	private static int ParseUnsignedInt(string elementName, string attributeName, string value)
	{
		int num;
		try
		{
			num = int.Parse(value, CultureInfo.InvariantCulture);
		}
		catch
		{
			throw new WebPartPageUserException(SPResource.GetString("WebConfigBadAttributeUnsignedInt", elementName, attributeName, value));
		}
		if (num < 0)
		{
			throw new WebPartPageUserException(SPResource.GetString("WebConfigBadAttributeUnsignedInt", elementName, attributeName, value));
		}
		return num;
	}
}
