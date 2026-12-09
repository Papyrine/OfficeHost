/// <summary>
/// The data elements of a cell storage ([MS-FSSHTTPB] 3.1.1): the current version of each data element by its
/// identifier, and the identifier of the Storage Index (2.2.1.12.2), which they are reached from.
/// </summary>
record CellStorage(IReadOnlyDictionary<ExtendedGuid, DataElement> Elements, ExtendedGuid StorageIndexId)
{
    public static CellStorage Create(IEnumerable<DataElement> elements, ExtendedGuid storageIndexId) =>
        new(new Dictionary<ExtendedGuid, DataElement>().With(elements), storageIndexId);

    /// <summary>
    /// The storage with data elements added: a data element replaces the one with its identifier, as a later version
    /// of it, such as the Storage Index of the next revision.
    /// </summary>
    public CellStorage With(IEnumerable<DataElement> added, ExtendedGuid storageIndexId) =>
        new(new Dictionary<ExtendedGuid, DataElement>(Elements).With(added), storageIndexId);

    /// <summary>
    /// The storage with the data elements of a Query Changes answer ([MS-FSSHTTPB] 3.1.4.2) added, as a client holds
    /// them. Each mapping of a Storage Index has a Serial Number of its own (2.2.1.12.2), and SharePoint sends in the
    /// Storage Index of an answer only the mappings the client's knowledge lacks (docs/fsshttp-notes.md): those are merged
    /// into the Storage Index the storage has, by what they map (the Storage Manifest, a cell, a revision), the answer's
    /// replacing the storage's, and the merged Storage Index, under the identifier the answer names, is the root. As an
    /// answer cannot say that a mapping is gone, the merged Storage Index keeps only the revisions its cells reach, and
    /// the storage what the Storage Index reaches. A null identifier, as a partial answer names, adds the data elements
    /// and keeps the root.
    /// </summary>
    public CellStorage WithChanges(IReadOnlyCollection<DataElement> elements, ExtendedGuid storageIndexId)
    {
        if (storageIndexId.IsNull)
        {
            return With(elements, StorageIndexId);
        }

        var answer = elements.OfType<StorageIndex>().LastOrDefault(_ => _.Id == storageIndexId);
        if (answer == null)
        {
            // named but not sent: the client has it
            return With(elements, storageIndexId);
        }

        var entries = answer.Entries;
        if (Elements.TryGetValue(StorageIndexId, out var element) &&
            element is StorageIndex held)
        {
            entries = Merge(held.Entries, answer.Entries);
        }

        return With([.. elements, answer with { Entries = entries }], storageIndexId)
            .WithReachedRevisions()
            .Prune();
    }

    /// <summary>
    /// The mappings of a Storage Index with those of a later one: the later replaces a mapping of the same key in its
    /// place, and adds the others after.
    /// </summary>
    static List<StorageIndexEntry> Merge(IReadOnlyList<StorageIndexEntry> held, IReadOnlyList<StorageIndexEntry> later)
    {
        var latest = new Dictionary<object, StorageIndexEntry>();
        foreach (var entry in later)
        {
            latest[Key(entry)] = entry;
        }

        var keys = new HashSet<object>();
        var merged = new List<StorageIndexEntry>();
        foreach (var entry in held.Concat(later))
        {
            var key = Key(entry);
            if (keys.Add(key))
            {
                merged.Add(latest.GetValueOrDefault(key, entry));
            }
        }

        return merged;
    }

    /// <summary>
    /// What a mapping maps: the Storage Manifest, a cell, or a revision.
    /// </summary>
    static object Key(StorageIndexEntry entry) =>
        entry switch
        {
            StorageIndexCellMapping cell => cell.Cell,
            StorageIndexRevisionMapping revision => revision.Revision,
            _ => typeof(StorageIndexManifestMapping)
        };

    /// <summary>
    /// The storage without the revision mappings that the cells of its Storage Index do not reach, through their current
    /// revisions and the base revisions of those. Unchanged when a manifest on the way is missing.
    /// </summary>
    CellStorage WithReachedRevisions()
    {
        var index = StorageIndex;
        var mappings = RevisionMappings();
        var reached = new HashSet<ExtendedGuid>();
        foreach (var cell in index.Entries.OfType<StorageIndexCellMapping>())
        {
            if (cell.MappingId.IsNull)
            {
                continue;
            }

            if (!Elements.TryGetValue(cell.MappingId, out var element) ||
                element is not CellManifest manifest)
            {
                return this;
            }

            var revision = manifest.CurrentRevision;
            while (!revision.IsNull && reached.Add(revision))
            {
                if (!mappings.TryGetValue(revision, out var manifestId) ||
                    !Elements.TryGetValue(manifestId, out var revisionElement) ||
                    revisionElement is not RevisionManifest revisionManifest)
                {
                    return this;
                }

                revision = revisionManifest.BaseRevisionId;
            }
        }

        var entries = index.Entries
            .Where(_ => _ is not StorageIndexRevisionMapping mapping || reached.Contains(mapping.Revision))
            .ToList();
        if (entries.Count == index.Entries.Count)
        {
            return this;
        }

        return With([index with { Entries = entries }], StorageIndexId);
    }

    public StorageIndex StorageIndex => Get<StorageIndex>(StorageIndexId);

    public T Get<T>(ExtendedGuid id)
        where T : DataElement
    {
        if (!Elements.TryGetValue(id, out var element))
        {
            throw new FssHttpDException($"No data element {id}, for a {typeof(T).Name}");
        }

        if (element is not T result)
        {
            throw new FssHttpDException($"The data element {id} is a {element.Type}, not a {typeof(T).Name}");
        }

        return result;
    }

    /// <summary>
    /// The revision manifest of a revision, through the revision mappings of the Storage Index.
    /// </summary>
    public RevisionManifest GetRevision(ExtendedGuid revisionId) =>
        GetRevision(revisionId, RevisionMappings());

    /// <summary>
    /// The revision manifest of a revision, through revision mappings read once by <see cref="RevisionMappings"/>, for a
    /// walk of many revisions.
    /// </summary>
    public RevisionManifest GetRevision(ExtendedGuid revisionId, IReadOnlyDictionary<ExtendedGuid, ExtendedGuid> mappings)
    {
        if (!mappings.TryGetValue(revisionId, out var manifestId))
        {
            throw new FssHttpDException($"No revision mapping for the revision {revisionId}");
        }

        return Get<RevisionManifest>(manifestId);
    }

    /// <summary>
    /// The Revision Manifest of each revision the Storage Index maps, by its first mapping.
    /// </summary>
    public Dictionary<ExtendedGuid, ExtendedGuid> RevisionMappings()
    {
        var mappings = new Dictionary<ExtendedGuid, ExtendedGuid>();
        foreach (var mapping in StorageIndex.Entries.OfType<StorageIndexRevisionMapping>())
        {
            mappings.TryAdd(mapping.Revision, mapping.MappingId);
        }

        return mappings;
    }

    /// <summary>
    /// The storage without the data elements that cannot be reached from the Storage Index: those of revisions no longer
    /// mapped, and the Object Groups and Object Data BLOBs only they referenced.
    /// </summary>
    public CellStorage Prune()
    {
        var reachable = new Dictionary<ExtendedGuid, DataElement>();
        foreach (var id in Reached())
        {
            if (Elements.TryGetValue(id, out var element))
            {
                reachable.TryAdd(id, element);
            }
        }

        return this with
        {
            Elements = reachable
        };
    }

    /// <summary>
    /// Whether the Storage Index reaches a data element the storage does not have.
    /// </summary>
    public bool HasMissing() =>
        Reached().Any(_ => !_.IsNull && !Elements.ContainsKey(_));

    /// <summary>
    /// The identifiers the Storage Index reaches, through the data elements the storage has: its mappings, and the Object
    /// Groups and Object Data BLOBs of the revisions it maps. A Revision Manifest mapped again, or an Object Group listed
    /// again, is walked once: the client writes the lists, and walking each listing would be quadratic.
    /// </summary>
    IEnumerable<ExtendedGuid> Reached()
    {
        yield return StorageIndexId;
        var revisions = new HashSet<ExtendedGuid>();
        var groups = new HashSet<ExtendedGuid>();
        foreach (var entry in StorageIndex.Entries)
        {
            yield return entry.MappingId;
            if (entry is not StorageIndexRevisionMapping ||
                !revisions.Add(entry.MappingId) ||
                !Elements.TryGetValue(entry.MappingId, out var element) ||
                element is not RevisionManifest revision)
            {
                continue;
            }

            foreach (var groupId in revision.ObjectGroups)
            {
                if (!groups.Add(groupId))
                {
                    continue;
                }

                yield return groupId;
                if (!Elements.TryGetValue(groupId, out var groupElement) ||
                    groupElement is not ObjectGroup group)
                {
                    continue;
                }

                foreach (var declaration in group.Declarations.OfType<ObjectDataBlobDeclaration>())
                {
                    yield return declaration.BlobId;
                }

                foreach (var data in group.Data.OfType<ObjectDataBlobReference>())
                {
                    yield return data.BlobId;
                }
            }
        }
    }
}