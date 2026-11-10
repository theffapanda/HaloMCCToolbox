using System.Text.Json.Nodes;

namespace HaloToolbox;

// Read the rank already submitted by MCC; never modify matchmaking tickets.
internal static class RankedSearch
{
    public static double? ReadRank(string body)
    {
        try
        {
            if (JsonNode.Parse(body) is not JsonObject root || root["ticketAttributes"] is not JsonObject attributes)
                return null;
            return attributes["AverageGroupSkillLevel"] is JsonValue value &&
                   value.TryGetValue<double>(out var rank) ? rank : null;
        }
        catch (System.Text.Json.JsonException) { return null; }
    }

}
