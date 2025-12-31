using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class RefinerConfigurationImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, RefinerConfiguration
{
	public DeepRefinementType RefinementType { get; set; }

	public float? Divisor { get; set; }

	public int? Intervals { get; set; }

	public int? Resolution { get; set; }

	public RefinerAlgorithm? Algorithm { get; set; }

	public string DefaultValue { get; set; }

	public int? CutoffMaxBuckets { get; set; }

	public Anchoring? Anchoring { get; set; }

	public RefinerConfigurationImpl(RefinerConfigurationDTO dtoRC, ServiceLocator<SchemaService> client)
		: base(client)
	{
		if (dtoRC != null)
		{
			Divisor = dtoRC.Divisor;
			Intervals = dtoRC.Intervals;
			Resolution = dtoRC.Resolution;
			if (dtoRC.Algorithm.HasValue)
			{
				Algorithm = (RefinerAlgorithm)dtoRC.Algorithm.Value;
			}
			DefaultValue = dtoRC.DefaultValue;
			CutoffMaxBuckets = dtoRC.CutoffMaxBucket;
			if (dtoRC.Anchoring.HasValue)
			{
				Anchoring = (Anchoring)dtoRC.Anchoring.Value;
			}
			RefinementType = (DeepRefinementType)dtoRC.RefinementType;
		}
	}

	public override bool Equals(object obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.GetType() != typeof(RefinerConfigurationImpl))
		{
			return false;
		}
		return Equals((RefinerConfigurationImpl)obj);
	}

	public bool Equals(RefinerConfigurationImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (object.Equals(obj.RefinementType, RefinementType) && obj.Divisor.Equals(Divisor) && obj.Intervals.Equals(Intervals) && obj.Resolution.Equals(Resolution) && obj.Algorithm.Equals(Algorithm) && object.Equals(obj.DefaultValue, DefaultValue) && obj.CutoffMaxBuckets.Equals(CutoffMaxBuckets))
		{
			return obj.Anchoring.Equals(Anchoring);
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = RefinementType.GetHashCode();
		hashCode = (hashCode * 397) ^ (Divisor.HasValue ? Divisor.Value.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ (Intervals.HasValue ? Intervals.Value : 0);
		hashCode = (hashCode * 397) ^ (Resolution.HasValue ? Resolution.Value : 0);
		hashCode = (hashCode * 397) ^ (Algorithm.HasValue ? Algorithm.Value.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ ((DefaultValue != null) ? DefaultValue.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ (CutoffMaxBuckets.HasValue ? CutoffMaxBuckets.Value : 0);
		return (hashCode * 397) ^ (Anchoring.HasValue ? Anchoring.Value.GetHashCode() : 0);
	}
}
