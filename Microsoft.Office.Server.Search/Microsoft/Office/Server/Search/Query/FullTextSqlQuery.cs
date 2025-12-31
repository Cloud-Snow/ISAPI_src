using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Represents a search query using the Enterprise SearchSQL Syntax.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FullTextSqlQuery : Query
{
	internal FullTextSqlQueryProperties FullTextSqlQueryProperties => base.QueryProperties as FullTextSqlQueryProperties;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FullTextSqlQuery" /> class, based on the specified site.</summary>
	/// <param name="site">A <see cref="T:Microsoft.SharePoint.SPSite" /> object representing the context for the Shared Service Provider. </param>
	public FullTextSqlQuery(SPSite site)
		: base(site)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FullTextSqlQuery" /> class, based on the specified application name.</summary>
	/// <param name="Application"></param>
	[Obsolete]
	public FullTextSqlQuery(string Application)
		: base(Application)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Query.FullTextSqlQuery" /> class, based on the specified Shared Service Provider context.</summary>
	/// <param name="context"></param>
	public FullTextSqlQuery(ServerContext context)
		: base(context)
	{
	}

	public FullTextSqlQuery(SearchServiceApplicationProxy Proxy)
		: base(Proxy)
	{
	}

	internal FullTextSqlQuery(SearchServiceApplication Application)
		: base(Application)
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
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.LogQueryStringMsgToULS(ULSTraceLevel.Verbose, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAlert_MalformedSerializedQueryXml_Error), "QueryString");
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
