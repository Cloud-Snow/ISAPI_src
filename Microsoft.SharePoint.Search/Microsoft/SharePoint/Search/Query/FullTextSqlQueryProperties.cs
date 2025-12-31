using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
public sealed class FullTextSqlQueryProperties : QueryProperties
{
	internal override int QueryTextMaxLength => 4096;

	public FullTextSqlQueryProperties()
	{
	}

	internal override PropertyBag BuildBag()
	{
		return new PropertyBag<FullTextSqlQueryProperties>(this);
	}

	public override object Clone()
	{
		FullTextSqlQueryProperties fullTextSqlQueryProperties = new FullTextSqlQueryProperties();
		InternalClone(fullTextSqlQueryProperties);
		return fullTextSqlQueryProperties;
	}
}
