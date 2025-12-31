using System;
using System.Runtime.Serialization;
using Microsoft.Ceres.NlpBase.RichTypes.QueryTree;
using Microsoft.Office.Server.Search.Query.Pipeline;

namespace Microsoft.Office.Server.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
public sealed class KeywordsInterpretation
{
	private string m_searchTerms;

	private Microsoft.Office.Server.Search.Query.Constraint m_richConstraints;

	private PropertyConstraintCollection m_propertyConstraints;

	[DataMember]
	internal Microsoft.Office.Server.Search.Query.Constraint RichConstraints
	{
		get
		{
			return m_richConstraints;
		}
		set
		{
			m_richConstraints = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	[DataMember]
	public string SearchTerms
	{
		get
		{
			return m_searchTerms;
		}
		internal set
		{
			m_searchTerms = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.PropertyConstraintCollection" />
	/// .</returns>
	[DataMember]
	[Obsolete("This property is deprecated.")]
	public PropertyConstraintCollection PropertyConstraints
	{
		get
		{
			return m_propertyConstraints;
		}
		internal set
		{
			m_propertyConstraints = value;
		}
	}

	public TreeNode IMSQueryTree { get; set; }

	internal bool DuplicatesQuery { get; set; }

	internal KeywordsInterpretation()
	{
		m_richConstraints = null;
		m_propertyConstraints = new PropertyConstraintCollection();
	}

	internal static KeywordsInterpretation CreateInstance()
	{
		return new KeywordsInterpretation();
	}

	internal void Parse(string keywords, SchemaInfoGetter schemaInfoGetter)
	{
		Microsoft.Office.Server.Search.Query.KeywordQueryParser keywordQueryParser = new Microsoft.Office.Server.Search.Query.KeywordQueryParser(keywords, schemaInfoGetter);
		keywordQueryParser.Parse(out m_richConstraints, out m_searchTerms);
	}

	internal void Parse(string keywords, ISchemaService schemaInfoGetter, Guid searchApplicationId, Guid siteId)
	{
		Microsoft.Office.Server.Search.Query.KeywordQueryImsTreeBuilder keywordQueryImsTreeBuilder = new Microsoft.Office.Server.Search.Query.KeywordQueryImsTreeBuilder(keywords, schemaInfoGetter, searchApplicationId, siteId);
		TreeNode queryTree = null;
		keywordQueryImsTreeBuilder.Parse(out queryTree, out m_searchTerms);
		IMSQueryTree = queryTree;
		DuplicatesQuery = keywordQueryImsTreeBuilder.DuplicatesQuery;
	}
}
