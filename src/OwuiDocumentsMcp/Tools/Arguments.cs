using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Text.Json.Nodes;
using OwuiDocumentsMcp.Office;

namespace OwuiDocumentsMcp.Tools;

/// <summary>Kennzeichnet beliebig verschachtelte Werte, z. B. für Platzhalter.</summary>
[AttributeUsage(AttributeTargets.Property)]
internal sealed class AnyValueAttribute : Attribute;

/// <summary>Kennzeichnet eine Auswahl wie "2-5,8". Modelle schicken sie oft als Liste, etwa ["2-5", 8].</summary>
[AttributeUsage(AttributeTargets.Property)]
internal sealed class SelectionTextAttribute : Attribute;

/// <summary>
/// Übersetzt die Argumente eines Werkzeugaufrufs in C#-Objekte und beschreibt sie als Schema. Nachsichtig bei
/// Eigenheiten kleiner Modelle (Zahlen als Text, Listen als JSON-Text), sonst mit Meldungen, die das Modell versteht.
/// </summary>
internal static class Arguments
{
    public static T Bind<T>(IDictionary<string, JsonElement>? arguments) =>
        // Ein Werkzeug ohne Argumente nimmt hin, was trotzdem kommt. Kleine Modelle schicken dort manchmal einen Platzhalter mit.
        typeof(T).GetProperties().Length == 0
            ? Activator.CreateInstance<T>()
            : (T)Fill(typeof(T), (arguments ?? new Dictionary<string, JsonElement>()).Select(entry => (entry.Key, entry.Value)), "");

    private static string NameOf(PropertyInfo property) => JsonNamingPolicy.SnakeCaseLower.ConvertName(property.Name);

    private static bool IsRequired(PropertyInfo property) => property.IsDefined(typeof(RequiredMemberAttribute));

    private static object Fill(Type type, IEnumerable<(string Name, JsonElement Value)> values, string path)
    {
        var properties = type.GetProperties().ToDictionary(NameOf, StringComparer.OrdinalIgnoreCase);
        var target = Activator.CreateInstance(type)!;
        var given = new HashSet<PropertyInfo>();
        foreach (var (name, value) in values)
        {
            var place = path.Length > 0 ? $"{path}.{name}" : name;
            if (!properties.TryGetValue(name, out var property))
            {
                throw Problem(place, $"this argument does not exist. Allowed: {string.Join(", ", properties.Keys)}");
            }

            if (value.ValueKind is JsonValueKind.Null or JsonValueKind.Undefined)
            {
                continue;
            }

            property.SetValue(target, value.ValueKind == JsonValueKind.Array && property.IsDefined(typeof(SelectionTextAttribute))
                ? Joined(value, place)
                : Read(value, property.PropertyType, place, property.GetCustomAttribute<ChoicesAttribute>()));
            given.Add(property);
        }

        return properties.Values.FirstOrDefault(property => IsRequired(property) && !given.Contains(property)) is { } missing
            ? throw Problem(path.Length > 0 ? $"{path}.{NameOf(missing)}" : NameOf(missing), "this argument is required")
            : target;
    }

    private static DocumentException Problem(string place, string text) => new($"Invalid arguments. {place}: {text}.");

    /// <summary>Eine Auswahl, die als Liste kam, in der Schreibweise des Arguments: aus ["6-9", 12] wird "6-9,12".</summary>
    private static string Joined(JsonElement list, string path) => string.Join(',', list.EnumerateArray().Select((item, index) => item.ValueKind switch
    {
        JsonValueKind.String => Text(item, $"{path}[{index}]"),
        JsonValueKind.Number => item.GetRawText(),
        _ => throw Problem($"{path}[{index}]", "expected a number or a range such as '2-5'"),
    }));

    private static object? Read(JsonElement value, Type type, string path, ChoicesAttribute? choices)
    {
        type = Nullable.GetUnderlyingType(type) ?? type;
        if (type == typeof(object))
        {
            return Plain(value, path);
        }

        if (type == typeof(string))
        {
            var text = value.ValueKind switch
            {
                JsonValueKind.String => Text(value, path),
                JsonValueKind.Number or JsonValueKind.True or JsonValueKind.False => value.GetRawText(),
                _ => throw Problem(path, "expected text"),
            };
            return choices is null
                ? text
                : choices.Values.FirstOrDefault(choice => choice.Equals(text, StringComparison.OrdinalIgnoreCase))
                    ?? throw Problem(path, $"'{text}' is not possible. Use one of: {string.Join(", ", choices.Values)}");
        }

        if (type == typeof(bool))
        {
            return value.ValueKind switch
            {
                JsonValueKind.True => true,
                JsonValueKind.False => false,
                JsonValueKind.String when bool.TryParse(Text(value, path), out var flag) => flag,
                _ => throw Problem(path, "expected true or false"),
            };
        }

        if (type == typeof(int) || type == typeof(double))
        {
            var isNumber = double.TryParse(
                value.ValueKind == JsonValueKind.String ? Text(value, path) : value.GetRawText(), NumberStyles.Float, CultureInfo.InvariantCulture, out var number);
            return type == typeof(double) && isNumber && double.IsFinite(number) ? (object)number
                : type == typeof(int) && isNumber && double.IsInteger(number) && Math.Abs(number) <= int.MaxValue ? (int)number
                : throw Problem(path, type == typeof(int) ? "expected a whole number" : "expected a number");
        }

        // Manche Modelle schicken Listen und Objekte als Text, der JSON enthält.
        if (value.ValueKind == JsonValueKind.String && Text(value, path).TrimStart() is ['[' or '{', ..] json)
        {
            try
            {
                using var document = JsonDocument.Parse(json);
                value = document.RootElement.Clone();
            }
            catch (JsonException error)
            {
                throw Problem(path, $"this is not valid JSON ({error.Message.Split('.')[0]})");
            }
        }

        if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(List<>))
        {
            var entry = type.GetGenericArguments()[0];
            var list = (IList)Activator.CreateInstance(type)!;
            if (value.ValueKind == JsonValueKind.String && entry == typeof(string))
            {
                list.Add(Text(value, path));
                return list;
            }

            if (value.ValueKind != JsonValueKind.Array)
            {
                throw Problem(path, "expected a list");
            }

            foreach (var (index, item) in value.EnumerateArray().Index())
            {
                list.Add(Entry(item, entry, $"{path}[{index}]", choices));
            }

            return list;
        }

        if (value.ValueKind != JsonValueKind.Object)
        {
            var isMap = type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Dictionary<,>);
            if (isMap && value.ValueKind == JsonValueKind.Array)
            {
                return Named(value, type, path, choices)
                    ?? throw Problem(path, "expected an object with the names as keys, such as {\"name\": …}, not a list");
            }

            throw Problem(path, "expected an object");
        }

        var fields = value.EnumerateObject().Select(field => (Name: Xml.Clean(field.Name), field.Value));
        if (type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Dictionary<,>))
        {
            var entry = type.GetGenericArguments()[1];
            var map = (IDictionary)Activator.CreateInstance(type)!;
            foreach (var (name, item) in fields)
            {
                map[name] = Entry(item, entry, $"{path}.{name}", choices);
            }

            return map;
        }

        return Fill(type, fields, path);
    }

    /// <summary>
    /// Kleine Modelle schicken Reihen mit Namen gern als Liste, etwa [{"name": "2025", "values": [1, 2]}], wie es viele
    /// Diagrammbibliotheken erwarten, oder als [{"2025": [1, 2]}]. Hat jeder Eintrag genau einen Namen und genau eine
    /// Liste, ist eindeutig, was gemeint ist.
    /// </summary>
    private static IDictionary? Named(JsonElement list, Type type, string path, ChoicesAttribute? choices)
    {
        var entry = type.GetGenericArguments()[1];
        if (!entry.IsGenericType || entry.GetGenericTypeDefinition() != typeof(List<>) || list.GetArrayLength() == 0)
        {
            return null;
        }

        var map = (IDictionary)Activator.CreateInstance(type)!;
        foreach (var item in list.EnumerateArray())
        {
            var fields = item.ValueKind == JsonValueKind.Object ? item.EnumerateObject().ToList() : [];
            var names = fields.FindAll(field => field.Value.ValueKind is JsonValueKind.String or JsonValueKind.Number);
            var lists = fields.FindAll(field => field.Value.ValueKind == JsonValueKind.Array);
            if (lists.Count != 1 || names.Count != fields.Count - 1 || fields.Count > 2)
            {
                return null;
            }

            // Ohne eigenes Feld für den Namen ist der Name das Feld, unter dem die Liste steht.
            var name = names.Count == 0 ? Xml.Clean(lists[0].Name)
                : names[0].Value.ValueKind == JsonValueKind.String ? Text(names[0].Value, path) : names[0].Value.GetRawText();
            map[name] = Entry(lists[0].Value, entry, $"{path}.{name}", choices);
        }

        return map;
    }

    private static object? Entry(JsonElement item, Type type, string path, ChoicesAttribute? choices) =>
        item.ValueKind != JsonValueKind.Null
            ? Read(item, type, path, choices)
            : type == typeof(object) || Nullable.GetUnderlyingType(type) is not null
                ? null
                : type == typeof(string) ? "" : throw Problem(path, "null is not possible here");

    private static object? Plain(JsonElement value, string path) => value.ValueKind switch
    {
        JsonValueKind.String => Text(value, path),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Number => value.TryGetInt64(out var whole) ? whole : value.GetDouble(),
        JsonValueKind.Array => value.EnumerateArray().Select((item, index) => Plain(item, $"{path}[{index}]")).ToList(),
        JsonValueKind.Object => value.EnumerateObject().GroupBy(field => Xml.Clean(field.Name))
            .ToDictionary(group => group.Key, group => Plain(group.Last().Value, $"{path}.{group.Key}")),
        _ => null,
    };

    private static string Text(JsonElement value, string path)
    {
        try
        {
            return Xml.Clean(value.GetString() ?? "");
        }
        catch (InvalidOperationException)
        {
            throw Problem(path, "the text contains broken characters");
        }
    }

    // Schema

    /// <summary>
    /// JSON-Schema ohne Verweise und ohne "null oder"-Varianten, weil viele lokale Modelle damit nicht umgehen können.
    /// </summary>
    public static JsonElement Schema<T>() => JsonSerializer.SerializeToElement(ObjectSchema(typeof(T)));

    private static JsonObject ObjectSchema(Type type)
    {
        var defaults = Activator.CreateInstance(type);
        var properties = new JsonObject();
        var required = new JsonArray();
        foreach (var property in type.GetProperties())
        {
            var name = NameOf(property);
            var schema = property.IsDefined(typeof(AnyValueAttribute))
                ? new JsonObject { ["type"] = "object", ["additionalProperties"] = true }
                : ValueSchema(property.PropertyType, property.GetCustomAttribute<ChoicesAttribute>());
            if (property.GetCustomAttribute<DescriptionAttribute>() is { } description)
            {
                schema["description"] = description.Description;
            }

            if (IsRequired(property))
            {
                required.Add(name);
            }
            else if (property.GetValue(defaults) is { } value and (string or bool or int))
            {
                schema["default"] = JsonSerializer.SerializeToNode(value);
            }

            properties[name] = schema;
        }

        var result = new JsonObject { ["type"] = "object", ["properties"] = properties, ["additionalProperties"] = false };
        if (required.Count > 0)
        {
            result["required"] = required;
        }

        return result;
    }

    private static JsonObject ValueSchema(Type type, ChoicesAttribute? choices)
    {
        static JsonObject Simple(string name) => new() { ["type"] = name };

        if (type == typeof(object))
        {
            return new JsonObject { ["anyOf"] = new JsonArray(Simple("string"), Simple("number"), Simple("boolean"), Simple("null")) };
        }

        type = Nullable.GetUnderlyingType(type) ?? type;
        if (type == typeof(string))
        {
            var text = Simple("string");
            if (choices is not null)
            {
                text["enum"] = new JsonArray([.. choices.Values.Select(choice => (JsonNode)choice)]);
            }

            return text;
        }

        if (type == typeof(bool) || type == typeof(int) || type == typeof(double))
        {
            return Simple(type == typeof(bool) ? "boolean" : type == typeof(int) ? "integer" : "number");
        }

        if (!type.IsGenericType)
        {
            return ObjectSchema(type);
        }

        var entry = type.GetGenericArguments()[^1];
        var inner = Nullable.GetUnderlyingType(entry) is { } number
            ? new JsonObject { ["anyOf"] = new JsonArray(ValueSchema(number, null), Simple("null")) }
            : ValueSchema(entry, choices);
        return type.GetGenericTypeDefinition() == typeof(List<>)
            ? new JsonObject { ["type"] = "array", ["items"] = inner }
            : new JsonObject { ["type"] = "object", ["additionalProperties"] = inner };
    }
}
