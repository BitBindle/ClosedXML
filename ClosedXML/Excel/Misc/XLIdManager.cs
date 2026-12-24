using System;
using System.Collections.Generic;

namespace ClosedXML.Excel
{
    internal class XLIdManager
    {
        private HashSet<Int32> _hash = new HashSet<Int32>();

        /// <summary>
        /// The last id that <see cref="GetNext"/> returned. All smaller ids are in use, because no method releases an id.
        /// </summary>
        private Int32 _lastId;

        public Int32 GetNext()
        {
            do
            {
                _lastId++;
            } while (!_hash.Add(_lastId));

            return _lastId;
        }
        public void Add(Int32 value)
        {
            _hash.Add(value);
        }
        public void Add(IEnumerable<Int32> values)
        {
            values.ForEach(v => _hash.Add(v));
        }
    }
}
