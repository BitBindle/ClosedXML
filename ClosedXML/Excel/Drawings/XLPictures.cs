using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.Linq;

namespace ClosedXML.Excel.Drawings
{
    internal class XLPictures : IXLPictures, IEnumerable<XLPicture>
    {
        private readonly List<XLPicture> _pictures = new List<XLPicture>();
        private readonly XLWorksheet _worksheet;

        public XLPictures(XLWorksheet worksheet)
        {
            _worksheet = worksheet;
            Deleted = new List<XLPicture>();
        }

        public int Count
        {
            [DebuggerStepThrough]
            get { return _pictures.Count; }
        }

        /// <summary>
        /// Deleted pictures that are in the drawing part.
        /// </summary>
        internal ICollection<XLPicture> Deleted { get; }

        public IXLPicture Add(Stream stream)
        {
            return Add(new XLPicture(_worksheet, stream));
        }

        public IXLPicture Add(Stream stream, string name)
        {
            return Add(new XLPicture(_worksheet, stream), name);
        }

        public IXLPicture Add(Stream stream, XLPictureFormat format)
        {
            return Add(new XLPicture(_worksheet, stream, format));
        }

        public IXLPicture Add(Stream stream, XLPictureFormat format, string name)
        {
            return Add(new XLPicture(_worksheet, stream, format), name);
        }

        public IXLPicture Add(string imageFile)
        {
            using var fs = File.OpenRead(imageFile);
            return Add(fs);
        }

        public IXLPicture Add(string imageFile, string name)
        {
            using var fs = File.OpenRead(imageFile);
            return Add(fs, name);
        }

        private XLPicture Add(XLPicture picture)
        {
            picture.Name = GetNextPictureName(Count + 1);
            _pictures.Add(picture);
            return picture;
        }

        private XLPicture Add(XLPicture picture, string name)
        {
            // The setter throws for a name that is not available. Set the name first, so the sheet does not get the picture.
            picture.Name = GetNextPictureName(Count + 1);
            picture.Name = name;
            _pictures.Add(picture);
            return picture;
        }

        public bool Contains(string pictureName)
        {
            return _pictures.Any(p => string.Equals(p.Name, pictureName, StringComparison.OrdinalIgnoreCase));
        }

        public void Delete(IXLPicture picture)
        {
            // Pictures of a loaded sheet can have the same name.
            if (picture is not XLPicture xlPicture || !_pictures.Contains(xlPicture))
                throw new ArgumentOutOfRangeException(nameof(picture), $"Picture {picture.Name} was not found.");

            Delete(xlPicture);
        }

        public void Delete(string pictureName)
        {
            var picturesToDelete = _pictures
                .Where(picture => picture.Name.Equals(pictureName, StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (!picturesToDelete.Any())
                throw new ArgumentOutOfRangeException(nameof(pictureName), $"Picture {pictureName} was not found.");

            foreach (var picture in picturesToDelete)
                Delete(picture);
        }

        private void Delete(XLPicture picture)
        {
            if (!string.IsNullOrEmpty(picture.RelId))
                Deleted.Add(picture);

            _pictures.Remove(picture);
        }

        IEnumerator<IXLPicture> IEnumerable<IXLPicture>.GetEnumerator()
        {
            return _pictures.Cast<IXLPicture>().GetEnumerator();
        }

        public IEnumerator<XLPicture> GetEnumerator()
        {
            return ((IEnumerable<XLPicture>)_pictures).GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator()
        {
            return GetEnumerator();
        }

        public IXLPicture Picture(string pictureName)
        {
            if (TryGetPicture(pictureName, out IXLPicture? p))
                return p;

            throw new ArgumentOutOfRangeException(nameof(pictureName), $"Picture {pictureName} was not found.");
        }

        public bool TryGetPicture(string pictureName, [NotNullWhen(true)] out IXLPicture? picture)
        {
            var match = _pictures.FirstOrDefault(p => p.Name.Equals(pictureName, StringComparison.OrdinalIgnoreCase));
            if (match is not null)
            {
                picture = match;
                return true;
            }
            picture = null;
            return false;
        }

        /// <summary>
        /// Add a loaded picture. The picture uses the <paramref name="imageStream"/> without a copy
        /// and owns it.
        /// </summary>
        /// <returns><c>false</c> if the graphic engine can't read the image.</returns>
        internal bool TryAddOwned(MemoryStream imageStream, string name, long id, [NotNullWhen(true)] out XLPicture? picture)
        {
            try
            {
                picture = Add(XLPicture.FromOwnedStream(_worksheet, imageStream));
            }
            catch (ArgumentException)
            {
                // The graphic engine throws this exception. The other data of the workbook does not need the image.
                picture = null;
                return false;
            }

            // Excel can save a picture with an empty name. Keep the generated name for it, as Excel does.
            if (!String.IsNullOrEmpty(name))
                picture.SetName(name);

            // The file can have an id two times or an id that is too large. The picture then keeps its generated id.
            if (id <= Int32.MaxValue && _pictures.All(p => p.Id != id))
                picture.Id = (Int32)id;

            return true;
        }

        /// <summary>
        /// Give a new generated name to each of the <paramref name="pictures"/> that has the name of a different picture.
        /// </summary>
        internal void RenameDuplicates(IEnumerable<XLPicture> pictures)
        {
            foreach (var picture in pictures)
            {
                var hasDuplicate = _pictures.Any(p => p != picture && p.Name.Equals(picture.Name, StringComparison.OrdinalIgnoreCase));
                if (hasDuplicate)
                    picture.SetName(GetNextPictureName(Count));
            }
        }

        private String GetNextPictureName(Int32 pictureNumber)
        {
            while (_pictures.Any(p => p.Name.Equals($"Picture {pictureNumber}", StringComparison.OrdinalIgnoreCase)))
            {
                pictureNumber++;
            }
            return $"Picture {pictureNumber}";
        }
    }
}
