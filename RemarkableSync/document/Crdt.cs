using System;
using System.Collections.Generic;
using System.Linq;

namespace RemarkableSync.document
{
    /**
     * Data structure representing CRDT sequence.
     */
    internal class CrdtSequenceItem<T>
    {
        public CrdtId item_id;
        public CrdtId left_id;
        public CrdtId right_id;
        public int deleted_length;
        public T value;

        public CrdtSequenceItem() { }

        public CrdtSequenceItem(CrdtId itemId, CrdtId leftId, CrdtId rightId, int deletedLength, T value)
        {
            item_id = itemId;
            left_id = leftId;
            right_id = rightId;
            deleted_length = deletedLength;
            this.value = value;
        }
    }

    /***
     * Ordered CRDT Sequence container.
     *
     * The Sequence contains `CrdtSequenceItem`s, each of which has an ID and
     * left/right IDs establishing a partial order.
     *
     * Iterating through the `CrdtSequence` yields IDs following this order.
     * Ordering is a port of rmscene's crdt_sequence.toposort_items.
     */
    internal class CrdtSequence<T>
    {
        private Dictionary<CrdtId, CrdtSequenceItem<T>> _items = new Dictionary<CrdtId, CrdtSequenceItem<T>>();

        public CrdtSequence() { }

        public CrdtSequence(IEnumerable<CrdtSequenceItem<T>> items)
        {
            foreach (var item in items ?? Enumerable.Empty<CrdtSequenceItem<T>>())
            {
                // last one wins if the file repeats an id
                _items[item.item_id] = item;
            }
        }

        public int Count => _items.Count;

        public override string ToString()
        {
            return $"CrdtSequence({_items.Count} items)";
        }

        public IEnumerable<CrdtId> GetSequence()
        {
            return ToposortItems(_items.Values);
        }

        public List<CrdtId> GetKeys()
        {
            return GetSequence().ToList();
        }

        public List<T> GetValues()
        {
            return GetKeys().Select(key => _items[key].value).ToList();
        }

        public IEnumerable<(CrdtId, T)> GetItems()
        {
            return GetKeys().Select(key => (key, _items[key].value));
        }

        public bool ContainsKey(CrdtId key)
        {
            return _items.ContainsKey(key);
        }

        public T GetItem(CrdtId key)
        {
            if (_items.ContainsKey(key))
            {
                return _items[key].value;
            }
            throw new KeyNotFoundException();
        }

        public List<CrdtSequenceItem<T>> GetSequenceItems()
        {
            return _items.Values.ToList();
        }

        public void Add(CrdtSequenceItem<T> item)
        {
            if (_items.ContainsKey(item.item_id))
            {
                throw new ArgumentException($"Already have item {item.item_id}");
            }
            _items[item.item_id] = item;
        }

        /**
         * Kahn's algorithm. When several items become ready at once (concurrent inserts at
         * the same position) the reMarkable places higher author ids first, then lower
         * sequence numbers.
         */
        private static IEnumerable<CrdtId> ToposortItems(IEnumerable<CrdtSequenceItem<T>> items)
        {
            var itemDict = new Dictionary<CrdtId, CrdtSequenceItem<T>>();
            foreach (var item in items)
            {
                itemDict[item.item_id] = item;
            }
            if (itemDict.Count == 0)
            {
                yield break;
            }

            // Sentinels use part1 = -1 so they never collide with real ids.
            CrdtId start = new CrdtId(-1, 0);
            CrdtId end = new CrdtId(-1, 1);

            CrdtId SideId(CrdtId sideId, bool left)
            {
                if (sideId == null || sideId.Equals(CrdtId.EndMarker) || !itemDict.ContainsKey(sideId))
                {
                    return left ? start : end;
                }
                return sideId;
            }

            var inDegree = new Dictionary<CrdtId, int> { [start] = 0, [end] = 0 };
            var dependents = new Dictionary<CrdtId, List<CrdtId>>();

            void AddEdge(CrdtId from, CrdtId to)
            {
                if (!dependents.TryGetValue(from, out var list))
                {
                    list = new List<CrdtId>();
                    dependents[from] = list;
                }
                list.Add(to);
                inDegree[to] = (inDegree.TryGetValue(to, out int d) ? d : 0) + 1;
                if (!inDegree.ContainsKey(from))
                {
                    inDegree[from] = 0;
                }
            }

            foreach (var item in itemDict.Values)
            {
                AddEdge(SideId(item.left_id, true), item.item_id);
                AddEdge(item.item_id, SideId(item.right_id, false));
            }

            int SortGroup(CrdtId id) => id.Equals(start) ? 0 : (id.Equals(end) ? 2 : 1);
            var ready = new SortedSet<CrdtId>(Comparer<CrdtId>.Create((a, b) =>
            {
                int c = SortGroup(a).CompareTo(SortGroup(b));
                if (c != 0) return c;
                c = b.part1.CompareTo(a.part1); // higher author first
                if (c != 0) return c;
                return a.part2.CompareTo(b.part2);
            }));
            foreach (var kv in inDegree)
            {
                if (kv.Value == 0)
                {
                    ready.Add(kv.Key);
                }
            }

            while (ready.Count > 0)
            {
                CrdtId node = ready.Min;
                ready.Remove(node);

                if (itemDict.ContainsKey(node))
                {
                    yield return node;
                }
                if (node.Equals(end))
                {
                    yield break;
                }
                if (dependents.TryGetValue(node, out var deps))
                {
                    foreach (var dep in deps)
                    {
                        inDegree[dep] -= 1;
                        if (inDegree[dep] == 0)
                        {
                            ready.Add(dep);
                        }
                    }
                }
            }
        }
    }

    public class CrdtId : IEquatable<CrdtId>
    {
        public static readonly CrdtId EndMarker = new CrdtId(0, 0);

        public int part1;
        public int part2;

        public CrdtId(int part1, int part2)
        {
            this.part1 = part1;
            this.part2 = part2;
        }

        public bool Equals(CrdtId other)
        {
            return other != null && other.part1 == part1 && other.part2 == part2;
        }

        public override bool Equals(object obj)
        {
            return Equals(obj as CrdtId);
        }

        public override int GetHashCode()
        {
            return (part1 * 397) ^ part2;
        }

        public override string ToString()
        {
            return $"CrdtId({part1}, {part2})";
        }
    }

    /**
     * Container for a last-write-wins value.
     */
    public class LwwValue<T>
    {
        public CrdtId timestamp;
        public T value;

        public LwwValue(CrdtId timestamp, T value)
        {
            this.timestamp = timestamp;
            this.value = value;
        }
    }
}
