using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents a search query using the SearchSQL Syntax.</summary>
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FullTextSqlQuery : Query
{
	internal FullTextSqlQueryProperties FullTextSqlQueryProperties => base.QueryProperties as FullTextSqlQueryProperties;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> class, based on the specified application name.</summary>
	/// <param name="Application"></param>
	public FullTextSqlQuery(string Application)
		: base(Application)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Search.Query.FullTextSqlQuery" /> class, based on the specified site.</summary>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object representing the context for the Shared Services Provider.</param>
	public FullTextSqlQuery(SPSite site)
		: base(site)
	{
	}

	internal override void SerializeQuery(XmlTextWriter xmlWriter)
	{
		base.SerializeQuery(xmlWriter);
		xmlWriter.WriteAttributeString("KeywordType", bool.FalseString);
		xmlWriter.WriteAttributeString("QueryString", FullTextSqlQueryProperties.QueryText);
		xmlWriter.WriteEndElement();
	}

	internal override void DeserializeQuery(XmlTextReader xmlReader)
	{
		base.DeserializeQuery(xmlReader);
		FullTextSqlQueryProperties.QueryText = xmlReader.GetAttribute("QueryString");
		if (string.IsNullOrEmpty(FullTextSqlQueryProperties.QueryText))
		{
			SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, StringResourceManager.GetString(LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "QueryString");
		}
	}

	internal override QueryProperties CreateQueryProperties()
	{
		return new FullTextSqlQueryProperties();
	}

	internal override ISearchQueryServiceApplication CreateQueryProxy(string Application)
	{
		return new FullTextSqlQueryInternal(Application);
	}

	internal override void PreQueryExecute()
	{
		throw new NotSupportedException();
	}
}
