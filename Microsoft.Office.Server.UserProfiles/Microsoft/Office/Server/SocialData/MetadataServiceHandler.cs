using System.Web;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.SocialData;

internal class MetadataServiceHandler
{
	private static string s_contextItemKey = "MetadataServiceHandler";

	private TermStore m_keywordTermStore;

	private bool? m_isAvailable = null;

	private SPSite Site { get; set; }

	public TermStore KeywordTermStore
	{
		get
		{
			if (Site != null && m_keywordTermStore == null)
			{
				TaxonomySession taxonomySession = new TaxonomySession(Site);
				m_keywordTermStore = taxonomySession.DefaultKeywordsTermStore;
			}
			return m_keywordTermStore;
		}
	}

	public bool IsAvailable
	{
		get
		{
			if (!m_isAvailable.HasValue)
			{
				if (KeywordTermStore != null && KeywordTermStore.IsOnline)
				{
					m_isAvailable = true;
				}
				else
				{
					m_isAvailable = false;
				}
			}
			return m_isAvailable.Value;
		}
	}

	private MetadataServiceHandler(SPSite site)
	{
		Site = site;
	}

	public static Microsoft.Office.Server.SocialData.MetadataServiceHandler GetHandler(HttpContext context)
	{
		Microsoft.Office.Server.SocialData.MetadataServiceHandler metadataServiceHandler = context.Items[s_contextItemKey] as Microsoft.Office.Server.SocialData.MetadataServiceHandler;
		if (metadataServiceHandler == null)
		{
			SPSite contextSite = SPControl.GetContextSite(context);
			metadataServiceHandler = new Microsoft.Office.Server.SocialData.MetadataServiceHandler(contextSite);
			context.Items[s_contextItemKey] = metadataServiceHandler;
		}
		return metadataServiceHandler;
	}
}
