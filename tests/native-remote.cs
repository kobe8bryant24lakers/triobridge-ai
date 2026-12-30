using System;
using System.Collections;
using System.Collections.Generic;
using System.Dynamic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;

namespace TrioBridge
{
// The connector with a Word that is in another program: what it asks of Word goes there line by
// line, and the answers come back (tests/helpers/word-windows.ts).
internal static class RemoteWord
{
    static readonly JavaScriptSerializer Json =
        new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 80 };

    class Remote : DynamicObject
    {
        readonly int id;
        public Remote(int id)
        {
            this.id = id;
        }
        object Ask(string what, object value, string more = null, object other = null)
        {
            var question = new Dictionary<string, object> { { "id", id }, { what, value } };
            if (more != null) question[more] = other;
            Say(question);
            var answer = (Dictionary<string, object>)Json.DeserializeObject(Console.In.ReadLine());
            if (answer.ContainsKey("error"))
                throw new COMException((string)answer["error"], Convert.ToInt32(answer["code"]));
            return Own(answer["value"]);
        }
        static object Own(object value)
        {
            var told = value as Dictionary<string, object>;
            if (told == null) return value;
            if (told.ContainsKey("ref")) return new Remote(Convert.ToInt32(told["ref"]));
            if (told.ContainsKey("date"))
                return new DateTime(1970, 1, 1).AddMilliseconds(Convert.ToDouble(told["date"]));
            return ((object[])told["list"]).Select(Own).ToList();
        }
        static object Given(object value)
        {
            var own = value as Remote;
            return own == null ? value : new Dictionary<string, object> { { "ref", own.id } };
        }
        public override bool TryGetMember(GetMemberBinder binder, out object result)
        {
            result = Ask("get", binder.Name);
            return true;
        }
        public override bool TrySetMember(SetMemberBinder binder, object value)
        {
            Ask("set", binder.Name, "value", Given(value));
            return true;
        }
        public override bool TryInvokeMember(InvokeMemberBinder binder, object[] args, out object result)
        {
            result = Ask("call", binder.Name, "args", args.Select(Given).ToArray());
            return true;
        }
        public override bool TryGetIndex(GetIndexBinder binder, object[] indexes, out object result)
        {
            result = Ask("item", indexes.Select(Given).ToArray());
            return true;
        }
        public override bool TryConvert(ConvertBinder binder, out object result)
        {
            result = binder.Type == typeof(IEnumerable) ? Ask("each", true) : null;
            return result != null;
        }
    }
    static void Say(object what)
    {
        Console.Out.WriteLine(Json.Serialize(what));
        Console.Out.Flush();
    }
    static void Main()
    {
        Console.InputEncoding = new UTF8Encoding(false);
        Console.OutputEncoding = new UTF8Encoding(false);
        for (string line = Console.In.ReadLine(); line != null; line = Console.In.ReadLine())
        {
            var asked = (Dictionary<string, object>)Json.DeserializeObject(line);
            Office.SecondsOutside = Convert.ToInt32(asked["seconds"]);
            var said = new Dictionary<string, object> { { "done", true } };
            try
            {
                said["value"] = Office.Dispatch(new Remote(0), null, "word", (Dictionary<string, object>)asked["request"]);
            }
            catch (InvalidOperationException error)
            {
                said["why"] = error.Message;
            }
            catch (Exception error)
            {
                said["why"] = error.ToString();
            }
            Say(said);
        }
    }
}
}
