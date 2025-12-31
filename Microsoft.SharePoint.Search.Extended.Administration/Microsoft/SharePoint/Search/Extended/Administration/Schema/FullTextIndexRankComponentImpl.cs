using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.Service.DTO;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Schema;

internal class FullTextIndexRankComponentImpl : ServiceClient<ServiceLocator<SchemaService>, SchemaService>, FullTextIndexRankComponent
{
	private readonly long RankProfileId;

	private readonly string FullTextIndexReferenceName;

	public FullTextIndex FullTextIndexReference
	{
		get
		{
			FullTextIndexDTO dto = interceptor.Execute(() => base.Service.GetFullTextIndex(FullTextIndexReferenceName));
			return new FullTextIndexImpl(dto, serviceLocator);
		}
	}

	public int ProximityWeight { get; set; }

	public int ContextWeight { get; set; }

	public FullTextIndexRankComponentImpl(long RankProfileId, FullTextIndexRankComponentDTO dto, ServiceLocator<SchemaService> serviceLocator)
		: base(serviceLocator)
	{
		this.RankProfileId = RankProfileId;
		FullTextIndexReferenceName = dto.FullTextIndexReference;
		ProximityWeight = dto.ProximityWeight;
		ContextWeight = dto.ContextWeight;
	}

	public void SetImportanceLevelWeight(FullTextIndexImportanceLevel ImportanceLevel, int Weight)
	{
		FullTextIndexDTO dto = interceptor.Execute(() => base.Service.GetFullTextIndex(FullTextIndexReferenceName));
		interceptor.ExecuteVoid(delegate
		{
			base.Service.SetImportanceLevelWeight(RankProfileId, dto.Id, (int)ImportanceLevel, Weight);
		});
	}

	public int GetImportanceLevelWeight(FullTextIndexImportanceLevel ImportanceLevel)
	{
		FullTextIndexDTO dto = interceptor.Execute(() => base.Service.GetFullTextIndex(FullTextIndexReferenceName));
		return interceptor.Execute(() => base.Service.GetImportanceLevelWeight(RankProfileId, dto.Id, (int)ImportanceLevel));
	}

	public void Update()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.UpdateFullTextIndexRankComponent(RankProfileId, new FullTextIndexRankComponentDTO(FullTextIndexReferenceName)
			{
				ContextWeight = ContextWeight,
				ProximityWeight = ProximityWeight
			});
		});
	}

	public void Delete()
	{
		interceptor.ExecuteVoid(delegate
		{
			base.Service.DeleteFullTextIndexRankComponent(RankProfileId, new FullTextIndexRankComponentDTO(FullTextIndexReferenceName)
			{
				ContextWeight = ContextWeight,
				ProximityWeight = ProximityWeight
			});
		});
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
		if (obj.GetType() != typeof(FullTextIndexRankComponentImpl))
		{
			return false;
		}
		return Equals((FullTextIndexRankComponentImpl)obj);
	}

	public bool Equals(FullTextIndexRankComponentImpl obj)
	{
		if (object.ReferenceEquals(null, obj))
		{
			return false;
		}
		if (object.ReferenceEquals(this, obj))
		{
			return true;
		}
		if (obj.RankProfileId == RankProfileId && object.Equals(obj.FullTextIndexReferenceName, FullTextIndexReferenceName) && obj.ProximityWeight == ProximityWeight)
		{
			return obj.ContextWeight == ContextWeight;
		}
		return false;
	}

	public override int GetHashCode()
	{
		int hashCode = RankProfileId.GetHashCode();
		hashCode = (hashCode * 397) ^ ((FullTextIndexReferenceName != null) ? FullTextIndexReferenceName.GetHashCode() : 0);
		hashCode = (hashCode * 397) ^ ProximityWeight;
		return (hashCode * 397) ^ ContextWeight;
	}
}
