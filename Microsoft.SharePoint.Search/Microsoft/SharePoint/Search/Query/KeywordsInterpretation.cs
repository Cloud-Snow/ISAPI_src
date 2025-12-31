using System;
using System.Runtime.Serialization;

namespace Microsoft.SharePoint.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
public sealed class KeywordsInterpretation
{
	private string m_searchTerms;

	private Constraint m_richConstraints;

	private PropertyConstraintCollection m_propertyConstraints;

	[DataMember]
	internal Constraint RichConstraints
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
		KeywordQueryParser keywordQueryParser = new KeywordQueryParser(keywords, schemaInfoGetter);
		keywordQueryParser.Parse(out m_richConstraints, out m_searchTerms);
	}
}
