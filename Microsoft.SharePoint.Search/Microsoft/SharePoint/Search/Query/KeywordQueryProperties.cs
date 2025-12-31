using System;
using System.Collections.Specialized;
using System.Diagnostics;
using System.Runtime.Serialization;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
public sealed class KeywordQueryProperties : QueryProperties
{
	private StringCollection _SelectProperties;

	private SortCollection _SortCollection;

	private ReorderingRuleCollection _ReorderingRuleCollection;

	private string _HiddenConstraints;

	private bool _EnableUrlSmashing;

	private bool _HiddenConstraintInterpretted;

	private StringCollection _RefinementFilters;

	private bool _EnableSorting;

	private int _MaxKeywordQueryTextLength;

	private Stopwatch _SerializationStopwatch;

	private Stopwatch _DeserializationStopwatch;

	internal override int QueryTextMaxLength => MaxKeywordQueryTextLength;

	[DataMember]
	public StringCollection SelectProperties
	{
		get
		{
			return _SelectProperties;
		}
		internal set
		{
			_SelectProperties = value;
		}
	}

	[DataMember]
	public SortCollection SortList
	{
		get
		{
			return _SortCollection;
		}
		internal set
		{
			_SortCollection = value;
		}
	}

	[DataMember]
	public ReorderingRuleCollection ReorderingRules
	{
		get
		{
			return _ReorderingRuleCollection;
		}
		internal set
		{
			_ReorderingRuleCollection = value;
		}
	}

	[DataMember]
	public string HiddenConstraints
	{
		get
		{
			return _HiddenConstraints;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				_HiddenConstraints = string.Empty;
				return;
			}
			if (!_deserializing)
			{
				ValidateQueryTextMaxLength(value.Length, "HiddenConstraints");
			}
			_HiddenConstraints = value;
			_HiddenConstraintInterpretted = false;
		}
	}

	[DataMember]
	public bool EnableUrlSmashing
	{
		get
		{
			return _EnableUrlSmashing;
		}
		set
		{
			_EnableUrlSmashing = value;
		}
	}

	[DataMember]
	public StringCollection RefinementFilters
	{
		get
		{
			return _RefinementFilters;
		}
		set
		{
			_RefinementFilters = value;
		}
	}

	internal bool HiddenConstraintInterpretted
	{
		get
		{
			return _HiddenConstraintInterpretted;
		}
		set
		{
			_HiddenConstraintInterpretted = value;
		}
	}

	[PropertyBagDataMember]
	public bool EnableSorting
	{
		get
		{
			EnsureInitialized();
			return _EnableSorting;
		}
		internal set
		{
			EnsureInitialized();
			_EnableSorting = value;
		}
	}

	[PropertyBagDataMember]
	public int MaxKeywordQueryTextLength
	{
		get
		{
			return _MaxKeywordQueryTextLength;
		}
		internal set
		{
			_MaxKeywordQueryTextLength = value;
		}
	}

	public KeywordQueryProperties()
	{
	}

	internal KeywordQueryProperties(bool setDefaults)
		: base(setDefaults)
	{
	}

	protected override void Initialize(bool shouldInitializeVersion)
	{
		base.Initialize(shouldInitializeVersion);
		SetKeywordPropertiesDefaults();
	}

	internal override PropertyBag BuildBag()
	{
		return new PropertyBag<KeywordQueryProperties>(this);
	}

	private void SetKeywordPropertiesDefaults()
	{
		_SelectProperties = new StringCollection();
		_SortCollection = new SortCollection();
		_ReorderingRuleCollection = new ReorderingRuleCollection();
		_HiddenConstraints = string.Empty;
		_EnableUrlSmashing = true;
		_HiddenConstraintInterpretted = false;
		_EnableSorting = true;
		_MaxKeywordQueryTextLength = 4096;
	}

	internal override void SetConfigurableDefaults(ISearchQueryServiceApplication searchApplication)
	{
		base.SetConfigurableDefaults(searchApplication);
		_MaxKeywordQueryTextLength = 4096;
	}

	public override object Clone()
	{
		KeywordQueryProperties keywordQueryProperties = new KeywordQueryProperties();
		keywordQueryProperties.MaxKeywordQueryTextLength = MaxKeywordQueryTextLength;
		InternalClone(keywordQueryProperties);
		return keywordQueryProperties;
	}

	protected override void ValidatePropertiesAfterDeserialization()
	{
		base.ValidatePropertiesAfterDeserialization();
		ValidateQueryTextMaxLength(HiddenConstraints.Length, "HiddenConstraints");
	}

	[OnSerializing]
	private void OnSerializingMethod(StreamingContext context)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
		{
			_SerializationStopwatch = Stopwatch.StartNew();
		}
	}

	[OnSerialized]
	private void OnSerializedMethod(StreamingContext context)
	{
		if (_SerializationStopwatch != null)
		{
			_SerializationStopwatch.Stop();
			Guid correlationId = base.CorrelationId;
			ULS.SendTraceTag(1978452u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "KeywordQueryProperties serialization took {0} ms {1}", _SerializationStopwatch.ElapsedMilliseconds, (correlationId != Guid.Empty) ? correlationId.ToString() : string.Empty);
			_SerializationStopwatch = null;
		}
	}

	[OnDeserializing]
	private void OnDeserializingMethod(StreamingContext context)
	{
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose))
		{
			_DeserializationStopwatch = Stopwatch.StartNew();
		}
	}

	[OnDeserialized]
	private void OnDeserializedMethod(StreamingContext context)
	{
		if (_DeserializationStopwatch != null)
		{
			_DeserializationStopwatch.Stop();
			Guid correlationId = base.CorrelationId;
			ULS.SendTraceTag(1978453u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "KeywordQueryProperties deserialization took {0} ms {1}", _DeserializationStopwatch.ElapsedMilliseconds, (correlationId != Guid.Empty) ? correlationId.ToString() : string.Empty);
			_DeserializationStopwatch = null;
		}
	}
}
