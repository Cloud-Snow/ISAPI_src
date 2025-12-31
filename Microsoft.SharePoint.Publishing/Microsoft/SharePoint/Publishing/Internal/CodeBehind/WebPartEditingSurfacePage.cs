using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Xml.Linq;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.SoapServer;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class WebPartEditingSurfacePage : ComponentPage
{
	internal static string WebPartMarkupHiddenFieldName = "htmlDesignWebPartMarkup";

	internal static Regex tagPrefixRegex = new Regex("<%@ *Register *TagPrefix=\"(?'TagPrefix'[^\"]*)\"(?'DllInfo'.*)%>", RegexOptions.IgnoreCase | RegexOptions.Compiled);

	private SPWeb currentWeb;

	protected HtmlGenericControl webpartPreviewDiv;

	internal static string tagPrePrefix = "a";

	private static XName assemblyNodeName = XName.Get("Assembly", "http://schemas.microsoft.com/WebPart/v2");

	private static XName typeNameNodeName = XName.Get("TypeName", "http://schemas.microsoft.com/WebPart/v2");

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack && !SPUtility.ValidateFormDigest())
		{
			throw new SecurityException();
		}
		currentWeb = SPContext.Current.Web;
		string text = DesignUtilities.FetchReqiredParamFromQueryString(base.Request, "WebPartUrl", "WebPartEditingSurfacePage");
		string previewPageContext = DesignUtilities.FetchReqiredParamFromQueryString(base.Request, "Url", "WebPartEditingSurfacePage");
		GetWebPartMetaData(text, out var webPartName, out var webPartDescription, out var _);
		string text2 = GetWebPartMarkup(text);
		string webPartMarkup = ConvertWebPartMarkup(text2);
		XElement xElement = ConvertMarkupToTree(webPartMarkup);
		XElement xElement2 = xElement.Elements().First();
		RemoveSPDSpecificAttributes(xElement2);
		AddWebPartId(xElement2);
		if (IsDWP(xElement2))
		{
			text2 = xElement2.ToString();
		}
		RearrangeMarkupIfDWP(xElement2);
		ComponentMarkup.AddPageDirectives(xElement, ComponentMarkup.PageDirectives.None);
		base.Component.Name = Resources.GetStringExViaSPUtility(webPartName);
		base.Component.ComponentName = checked(text.Substring(text.LastIndexOf('/') + 1, text.LastIndexOf('.') - text.LastIndexOf('/') - 1));
		base.Component.HasDivAround = false;
		base.Component.Description = Resources.GetStringExViaSPUtility(webPartDescription);
		base.Component.Icon = SPUtility.ContextImagesRoot + "webparts32.png";
		base.Component.PreviewPageContext = previewPageContext;
		base.Component.MarkupTree = xElement;
		if (!IsDWP(xElement2))
		{
			text2 = base.Component.ConvertMarkupTreeToControlMarkup();
			DesignUtilities.AddAngleBracketsForResourceString(xElement2);
		}
		bool flag = false;
		if (base.Component.HasSafeControls())
		{
			Control control = ParseControl(text2);
			flag = DesignUtilities.IsControlContainsType(control, typeof(ScriptWebPart));
			if (flag)
			{
				webpartPreviewDiv.Controls.Add(control);
			}
		}
		base.Component.ConvertMarkupTreeToSnippet(!flag);
		SPPageContentManager.RegisterHiddenField(Page, WebPartMarkupHiddenFieldName, text2);
		base.OnLoad(e);
	}

	private void GetWebPartMetaData(string webPartUrl, out string webPartName, out string webPartDescription, out string webPartIcon)
	{
		SPFile file = currentWeb.GetFile(webPartUrl);
		webPartName = file.Title;
		webPartDescription = file.Properties["WebPartDescription"] as string;
		webPartIcon = file.Properties["WebPartPartImageLarge"] as string;
	}

	private string GetWebPartMarkup(string webPartUrl)
	{
		if (Page.IsPostBack)
		{
			string text = Page.Request.Form[WebPartMarkupHiddenFieldName];
			return SPHttpUtility.HtmlDecode(text.Trim());
		}
		return currentWeb.GetFileAsString(webPartUrl);
	}

	private static string ConvertWebPartMarkup(string initialWebPartMarkup)
	{
		WebPartPagesWebService webPartPagesWebService = new WebPartPagesWebService();
		return webPartPagesWebService.ConvertWebPartFormat(initialWebPartMarkup, FormatConversionOption.ConvertToWebPartDesignerPersistenceFormat);
	}

	private static string GetPrefixTagFromDllInfo(string dllInfo)
	{
		return string.Format(CultureInfo.InvariantCulture, tagPrePrefix + "{0:x8}", new object[1] { dllInfo.GetHashCode() });
	}

	private static XElement ConvertMarkupToTree(string webPartMarkup)
	{
		XElement xElement = new XElement("markup");
		DesignUtilities.AddPageDirective(xElement, "__designer", "SPD");
		MatchCollection matchCollection = tagPrefixRegex.Matches(webPartMarkup);
		foreach (Match item in matchCollection)
		{
			webPartMarkup = webPartMarkup.Replace(item.Value, "");
			string value = item.Groups["TagPrefix"].Value;
			if (value == "cc1")
			{
				string value2 = item.Groups["DllInfo"].Value;
				string prefixTagFromDllInfo = GetPrefixTagFromDllInfo(value2);
				DesignUtilities.AddPageDirective(xElement, prefixTagFromDllInfo, value2);
				webPartMarkup = webPartMarkup.Replace("cc1:", prefixTagFromDllInfo + ":");
			}
			else if (value != "asp")
			{
				string value3 = item.Groups["DllInfo"].Value;
				DesignUtilities.AddPageDirective(xElement, value, value3);
			}
		}
		return DesignUtilities.SetMarkupTree(xElement, webPartMarkup);
	}

	private static void RemoveSPDSpecificAttributes(XElement webPartMarkupNode)
	{
		IEnumerable<XAttribute> enumerable = from item in webPartMarkupNode.DescendantNodes().OfType<XElement>().Attributes()
			where item.Name.Namespace != null && string.Equals(item.Name.NamespaceName, "__designer", StringComparison.Ordinal)
			select item;
		foreach (XAttribute item in enumerable)
		{
			item.Remove();
		}
	}

	private static string ConvertGuidStringToIdAttributeValue(string guidString)
	{
		return "g_" + guidString.Replace('-', '_').Replace("{", "").Replace("}", "");
	}

	private static void AddWebPartId(XElement webPartMarkupNode)
	{
		if (IsDWP(webPartMarkupNode))
		{
			string guidString = Guid.NewGuid().ToString("D");
			string value = ConvertGuidStringToIdAttributeValue(guidString);
			webPartMarkupNode.Add(new XElement(webPartMarkupNode.Name.Namespace + "ID", new XText(value)));
			return;
		}
		XAttribute xAttribute = webPartMarkupNode.Attribute("__WebPartId");
		if (xAttribute != null)
		{
			string value2 = ConvertGuidStringToIdAttributeValue(xAttribute.Value);
			webPartMarkupNode.SetAttributeValue("ID", value2);
		}
	}

	private static bool IsDWP(XElement webPartMarkupNode)
	{
		return webPartMarkupNode.GetDefaultNamespace().NamespaceName == "http://schemas.microsoft.com/WebPart/v2";
	}

	private static void RearrangeMarkupIfDWP(XElement webPartMarkupNode)
	{
		if (IsDWP(webPartMarkupNode))
		{
			XElement xElement = webPartMarkupNode.Element(assemblyNodeName);
			XElement xElement2 = webPartMarkupNode.Element(typeNameNodeName);
			xElement.Remove();
			xElement2.Remove();
			DesignUtilities.ParseTypeName(xElement2.Value, out var nameSpace, out var className, out var tagPrefix);
			string dllInfo = "Namespace=\"" + nameSpace + "\" Assembly=\"" + xElement.Value + "\"";
			DesignUtilities.AddPageDirective(webPartMarkupNode.Parent, tagPrefix, dllInfo);
			XNamespace xNamespace = "namespace";
			XElement xElement3 = new XElement(xNamespace + className, new XAttribute(XNamespace.Xmlns + tagPrefix, "namespace"), new XAttribute("runat", "server"), new XAttribute("webpart", "true"));
			webPartMarkupNode.ReplaceWith(xElement3);
			xElement3.Add(webPartMarkupNode);
		}
	}
}
