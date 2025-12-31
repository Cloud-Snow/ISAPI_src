using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Threading;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Serves as the base class for implementing element types within Windows SharePoint Services.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPElementDefinition
{
	internal const string c_tagElements = "Elements";

	internal const string c_attrId = "Id";

	internal const string c_attrLocation = "Location";

	internal const string c_attrGroupId = "GroupId";

	internal const string c_attrMenuGroupId = "MenuGroupId";

	private SPElementManifest m_mfst;

	private XmlNode m_xnDefinition;

	private XmlNode m_xnDefinitionUnlocalized;

	private XmlNode m_xnDefinitionFixedUp;

	private SPFeatureDefinition m_featdef;

	private XmlNamespaceManager m_nsmgr;

	private static Dictionary<string, Type> s_dictElementTypes;

	/// <summary>Gets the type of the element.</summary>
	/// <returns>A string that identifies the element type, which can be, for example, ListTemplate, CustomAction, ContentType, Module, CustomActionGroup, Field, Workflow, or HideCustomAction.</returns>
	public string ElementType => XmlDefinition.Name;

	/// <summary>Gets the ID of the element definition.</summary>
	/// <returns>A string that contains the ID of the element definition.</returns>
	public string Id => GetRootAttrVal("Id");

	/// <summary>Gets or sets the element tree that is contained within the Element tag of the XML definition.</summary>
	/// <returns>A System.Xml.XmlNode object that represents the element tree that is contained within the Element tag, such as the following: Copy Code&lt;ListTemplate Name="workflowProcess" Type="118" BaseType="0" Hidden="TRUE" HiddenList="TRUE" OnQuickLaunch="FALSE" SecurityBits="11" DisplayName="Custom Workflow Process" Description="Custom Workflow Process tracking list for this web." Image="/_layouts/images/itgen.gif" xmlns="http://schemas.microsoft.com/sharepoint/" /&gt;</returns>
	public XmlNode XmlDefinition
	{
		get
		{
			return m_xnDefinition;
		}
		internal set
		{
			m_xnDefinition = value;
			m_xnDefinitionFixedUp = null;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	internal XmlNode XmlDefinitionWithResourceTokens
	{
		get
		{
			return m_xnDefinitionUnlocalized;
		}
		set
		{
			m_xnDefinitionUnlocalized = value;
		}
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	internal XmlNode XmlDefinitionWithListIds
	{
		get
		{
			return m_xnDefinitionFixedUp;
		}
		set
		{
			m_xnDefinitionFixedUp = value;
		}
	}

	/// <summary>Gets or sets the Feature definition to which the element definition belongs.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPFeatureDefinition" /> object that specifies the Feature definition.</returns>
	public SPFeatureDefinition FeatureDefinition
	{
		get
		{
			return m_featdef;
		}
		internal set
		{
			m_featdef = value;
		}
	}

	internal SPElementManifest ElementManifest
	{
		get
		{
			return m_mfst;
		}
		set
		{
			m_mfst = value;
		}
	}

	public virtual string UIVersion => null;

	/// <summary>Gets a namespace manager to use in XPath queries.</summary>
	/// <returns>A System.Xml.NamespaceManager object that represents the namespace manager.</returns>
	protected XmlNamespaceManager NamespaceManager
	{
		get
		{
			EnsureNamespaceManager();
			return m_nsmgr;
		}
	}

	/// <summary>Gets a Windows SharePoint Services prefix to be used in XPath queries in conjunction with the Namespace Manager.</summary>
	/// <returns>A string that contains a Windows SharePoint Services prefix.</returns>
	protected static string WssPrefix => SPFeatureDefinition.WssPrefix;

	internal static Dictionary<string, Type> ElementTypesDict
	{
		get
		{
			EnsureElementTypeDict();
			return s_dictElementTypes;
		}
	}

	internal virtual bool SupportsAppLogicUpgrade(SPWeb web)
	{
		return false;
	}

	/// <summary>Returns the value of an attribute that is specified within the root element of the definition.</summary>
	/// <returns>A string that contains the value of the attribute that is specified within the root element, or null if the attribute not exist.</returns>
	/// <param name="attrName">A string that specifies the name of the attribute.</param>
	protected string GetRootAttrVal(string attrName)
	{
		return SPUtility.XmlGetAttrVal(XmlDefinition, attrName);
	}

	/// <summary>Returns the value of the specified root attribute as an integer.</summary>
	/// <returns>A 32-bit integer that indicates the value of the specified root attribute.</returns>
	/// <param name="attrName">A string that specifies the name of the attibute.</param>
	/// <param name="nDefault">A 32-bit integer that specifies a default value.</param>
	protected int GetRootAttrAsInt32(string attrName, int nDefault)
	{
		return SPUtility.XmlAttrAsInt32(XmlDefinition, attrName, nDefault);
	}

	/// <summary>Returns the value of the specified root attribute as a Windows SharePoint Services permission.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPBasePermissions" /> value that indicates the permission.</returns>
	/// <param name="attrName">A string that specifies the name of the attribute.</param>
	protected SPBasePermissions GetRootAttrAsPermissions(string attrName)
	{
		return SPUtility.XmlAttrAsPermissions(XmlDefinition, attrName);
	}

	/// <summary>Returns the value of the specified root attribute as a Boolean value.</summary>
	/// <returns>If an attribute is specified, returns true if the attribute value equals true, and returns false if the attribute value equals false. If an attribute is not specified, returns false.</returns>
	/// <param name="attrName">A string that specifies the name of the attribute.</param>
	protected bool GetRootAttrIsTrue(string attrName)
	{
		return SPUtility.XmlIsAttrTrue(XmlDefinition, attrName);
	}

	/// <summary>Returns the value of the specified root attribute as a Boolean value.</summary>
	/// <returns>If an attribute is specified, returns true if the attribute value equals false, and returns false if the attribute value equals true. If an attribute is not specified, returns false.</returns>
	/// <param name="attrName">A string that specifies the name of the attribute.</param>
	protected bool GetRootAttrIsFalse(string attrName)
	{
		return SPUtility.XmlIsAttrFalse(XmlDefinition, attrName);
	}

	internal static SPElementDefinition CreateAppropriateElementType(XmlNode xnElementDefinition, XmlNode xnElementDefinitionUnlocalized, SPFeatureDefinition featdef, SPElementManifest mfst)
	{
		SPElementDefinition sPElementDefinition = null;
		Dictionary<string, Type> elementTypesDict = ElementTypesDict;
		if (elementTypesDict.ContainsKey(xnElementDefinition.Name))
		{
			Type type = elementTypesDict[xnElementDefinition.Name];
			sPElementDefinition = (SPElementDefinition)Activator.CreateInstance(type);
			sPElementDefinition.XmlDefinition = xnElementDefinition;
			sPElementDefinition.XmlDefinitionWithResourceTokens = xnElementDefinitionUnlocalized;
			sPElementDefinition.FeatureDefinition = featdef;
			sPElementDefinition.ElementManifest = mfst;
		}
		return sPElementDefinition;
	}

	internal SPElementDefinition()
	{
	}

	internal virtual void ElementActivated(SPFeaturePropertyCollection props, SPSqlCommand sqlcmdAppendOnly, SPWebApplication webapp, SPSite site, SPWeb web, bool fForce)
	{
	}

	internal virtual void ElementDeactivating(SPSqlCommand sqlcmdAppendOnly, SPWebApplication webapp, SPSite site, SPWeb web, bool fForce)
	{
	}

	internal virtual void Validate()
	{
		bool flag = false;
		Type type = GetType();
		SPFeatureDefinition featureDefinition = FeatureDefinition;
		SPFeatureScope scope = FeatureDefinition.Scope;
		if (!((!(type == typeof(SPContentTypeBindingElement)) && !(type == typeof(SPEventElement)) && !(type == typeof(SPListInstanceElement)) && !(type == typeof(SPListTemplateElement)) && !(type == typeof(SPModuleElement)) && !(type == typeof(SPFieldElement)) && !(type == typeof(SPPropertyBagElement)) && !(type == typeof(SPWorkflowActionsElement)) && !(type == typeof(SPWorkflowActions4Element)) && !(type == typeof(SPContentTypeElement))) ? ((type == typeof(SPWorkflowElement)) ? (scope == SPFeatureScope.Site) : ((!(type == typeof(SPCustomViewElement)) && !(type == typeof(SPBdcModelElement))) ? ((type == typeof(SPDocumentConverterElement)) ? (scope == SPFeatureScope.WebApplication) : ((type == typeof(SPTemplateAssociationElement)) ? (scope == SPFeatureScope.Site || scope == SPFeatureScope.WebApplication || scope == SPFeatureScope.Farm) : (type == typeof(SPControlElement) || type == typeof(SPCustomActionElement) || type == typeof(SPCustomActionGroupElement) || type == typeof(SPHideCustomActionElement) || type == typeof(WebPartAdderExtensionElement) || type == typeof(SPClientWebPartElement) || ((type == typeof(SPWebTemplateElement)) ? ((SPFeatureScope.Site == scope || scope == SPFeatureScope.Farm || SPFeatureScope.Web == scope) ? 1 : 0) : ((type == typeof(SPWorkflowAssociationElement)) ? ((SPFeatureScope.Web == scope) ? 1 : 0) : ((!(type == typeof(SPEmailTemplateElement)) || scope == SPFeatureScope.Farm || scope == SPFeatureScope.WebApplication) ? 1 : 0))) != 0))) : (scope == SPFeatureScope.Web))) : (scope == SPFeatureScope.Web || scope == SPFeatureScope.Site)))
		{
			string name = m_xnDefinition.Name;
			string text = scope.ToString();
			ULS.SendTraceTag(895840631u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Element with type '{0}' occurring in Feature '{1}' (id '{2}'), manifest '{3}' has invalid scope '{4}'.", name, featureDefinition.DisplayName, featureDefinition.Id, ElementManifest.FeatureRelativePath, text);
			throw new InvalidOperationException(SPResource.GetString("InvalidFeatureElementScope", name, text));
		}
	}

	private void EnsureNamespaceManager()
	{
		if (m_nsmgr == null)
		{
			XmlNameTable nameTable = new NameTable();
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(nameTable);
			xmlNamespaceManager.AddNamespace("wss", "http://schemas.microsoft.com/sharepoint/");
			m_nsmgr = xmlNamespaceManager;
		}
	}

	private static void EnsureElementTypeDict()
	{
		if (s_dictElementTypes == null)
		{
			Dictionary<string, Type> dictionary = new Dictionary<string, Type>();
			dictionary.Add(SPClientWebPartElement.RootTag, typeof(SPClientWebPartElement));
			dictionary.Add(SPContentTypeBindingElement.RootTag, typeof(SPContentTypeBindingElement));
			dictionary.Add(SPContentTypeElement.RootTag, typeof(SPContentTypeElement));
			dictionary.Add(SPControlElement.RootTag, typeof(SPControlElement));
			dictionary.Add(SPCustomActionElement.RootTag, typeof(SPCustomActionElement));
			dictionary.Add(SPCustomActionGroupElement.RootTag, typeof(SPCustomActionGroupElement));
			dictionary.Add(SPCustomViewElement.RootTag, typeof(SPCustomViewElement));
			dictionary.Add(SPDocumentConverterElement.RootTag, typeof(SPDocumentConverterElement));
			dictionary.Add(SPEventElement.RootTag, typeof(SPEventElement));
			dictionary.Add(SPFieldElement.RootTag, typeof(SPFieldElement));
			dictionary.Add(SPHideCustomActionElement.RootTag, typeof(SPHideCustomActionElement));
			dictionary.Add(SPListInstanceElement.RootTag, typeof(SPListInstanceElement));
			dictionary.Add(SPListTemplateElement.RootTag, typeof(SPListTemplateElement));
			dictionary.Add(SPModuleElement.RootTag, typeof(SPModuleElement));
			dictionary.Add(SPPropertyBagElement.RootTag, typeof(SPPropertyBagElement));
			dictionary.Add(SPWorkflowActionsElement.RootTag, typeof(SPWorkflowActionsElement));
			dictionary.Add(SPWorkflowActions4Element.RootTag, typeof(SPWorkflowActions4Element));
			dictionary.Add(SPTemplateAssociationElement.RootTag, typeof(SPTemplateAssociationElement));
			dictionary.Add(SPUserMigratorElement.RootTag, typeof(SPUserMigratorElement));
			dictionary.Add(SPGroupMigratorElement.RootTag, typeof(SPGroupMigratorElement));
			dictionary.Add(SPWorkflowElement.RootTag, typeof(SPWorkflowElement));
			dictionary.Add(WebPartAdderExtensionElement.RootTag, typeof(WebPartAdderExtensionElement));
			dictionary.Add(SPWebTemplateElement.RootTag, typeof(SPWebTemplateElement));
			dictionary.Add(SPWorkflowAssociationElement.RootTag, typeof(SPWorkflowAssociationElement));
			dictionary.Add(SPBdcModelElement.RootTag, typeof(SPBdcModelElement));
			dictionary.Add(SPEmailTemplateElement.RootTag, typeof(SPEmailTemplateElement));
			Interlocked.CompareExchange(ref s_dictElementTypes, dictionary, null);
		}
	}
}
