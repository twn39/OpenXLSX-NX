/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#ifndef OPENXLSX_XLDOCUMENT_HPP
#define OPENXLSX_XLDOCUMENT_HPP

#ifdef _MSC_VER    // conditionally enable MSVC specific pragmas to avoid other compilers warning about unknown pragmas
#    pragma warning(push)
#    pragma warning(disable : 4251)
#    pragma warning(disable : 4275)
#endif    // _MSC_VER

// ===== External Includes ===== //
#include <algorithm>    // std::find_if
#include <cstdint>
#include <functional>
#include <gsl/gsl>
#include <list>
#include <map>
#include <memory>          // std::unique_ptr
#include <shared_mutex>    // std::shared_mutex
#include <string>
#include <string_view>
#include <unordered_map>    // O(1) shared string lookup

// ===== OpenXLSX Includes ===== //
#include "IZipArchive.hpp"
#include "OpenXLSX-Exports.hpp"
#include "XLChart.hpp"
#include "XLCommandQuery.hpp"
#include "XLComments.hpp"
#include "XLContentTypes.hpp"
#include "XLDrawing.hpp"
#include "XLInternalAccess.hpp"
#include "XLPackagePartFactory.hpp"
#include "XLPackageServices.hpp"
#include "XLProperties.hpp"
#include "XLRelationships.hpp"
#include "XLSharedStringTable.hpp"
#include "XLSharedStrings.hpp"
#include "XLStringArena.hpp"
#include "XLStyles.hpp"
#include "XLTables.hpp"
#include "XLThreadedComments.hpp"
#include "XLWorkbook.hpp"
#include "XLXmlData.hpp"
#include "XLZipArchive.hpp"

namespace OpenXLSX
{
    constexpr const unsigned int pugi_parse_settings = 0x001e;

    constexpr const bool XLForceOverwrite = true;     // readability constant for 2nd parameter of XLDocument::saveAs
    constexpr const bool XLDoNotOverwrite = false;    //  "

    /**
     * @brief The XLDocumentProperties class is an enumeration of the possible properties (metadata) that can be set
     * for a XLDocument object (and .xlsx file)
     */
    enum class XLProperty {
        Title,
        Subject,
        Creator,
        Keywords,
        Description,
        LastModifiedBy,
        LastPrinted,
        CreationDate,
        ModificationDate,
        Category,
        Application,
        DocSecurity,
        ScaleCrop,
        Manager,
        Company,
        LinksUpToDate,
        SharedDoc,
        HyperlinkBase,
        HyperlinksChanged,
        AppVersion
    };

    /**
     * @brief This class encapsulates the concept of an excel file. It is different from the XLWorkbook, in that an
     * XLDocument holds an XLWorkbook together with its metadata, as well as methods for opening,
     * closing and saving the document.\n<b><em>The XLDocument is the entrypoint for clients
     * using the RapidXLSX library.</em></b>
     */
    class OPENXLSX_EXPORT XLDocument final : public XLPackageServices, public XLPackagePartFactory, public XLSharedStringTable
    {
    public:
        struct SharedFormula
        {
            std::string formula;
            uint32_t    baseRow;
            uint16_t    baseCol;
        };

        // =========================================================================
        // 受限的内部特权 API (Restricted Internal API)
        // 只有持有 XLInternalAccess 通行证的类才能调用，普通用户代码无法编译。
        // =========================================================================

        [[nodiscard]] XLXmlData* getXmlData(XLInternalAccess, std::string_view path, bool doNotThrow = false)
        { return getXmlData(path, doNotThrow); }

        [[nodiscard]] const XLXmlData* getXmlData(XLInternalAccess, std::string_view path, bool doNotThrow = false) const
        { return getXmlData(path, doNotThrow); }

        XLXmlData* addXmlData(XLInternalAccess, const std::string& path, const std::string& id, XLContentType type)
        { return &m_data.emplace_back(this, path, id, type); }

        std::map<void*, std::unordered_map<uint32_t, SharedFormula>>& sharedFormulas(XLInternalAccess) const { return m_sharedFormulas; }

        //---------- Public Member Functions
    public:
        /**
         * @brief Default constructor. Initializes an empty document package with a default ZIP archive.
         */
        explicit XLDocument(const IZipArchive& zipArchive = XLZipArchive());

        /**
         * @brief Path-based constructor. Loads an existing document or sets the target path for a new one.
         * @param docPath Non-owning view to the file path to minimize memory overhead during initialization.
         */
        explicit XLDocument(std::string_view docPath, const IZipArchive& zipArchive = XLZipArchive());

        /**
         * @brief Legacy string constructor. Maintained to resolve ambiguity with IZipArchive's template constructor
         * when passing string literals or std::string.
         */
        explicit XLDocument(const std::string& docPath, const IZipArchive& zipArchive = XLZipArchive());

        XLDocument(const XLDocument& other)     = delete;
        XLDocument(XLDocument&& other) noexcept = default;
        ~XLDocument();
        XLDocument& operator=(const XLDocument& other)     = delete;
        XLDocument& operator=(XLDocument&& other) noexcept = default;

        void showWarnings();
        void suppressWarnings();

        /**
         * @brief Open an existing .xlsx package. Uses std::string_view for zero-copy path processing.
         * @param fileName Path to the file to open.
         */
        void open(std::string_view fileName);

        /**
         * @brief Cap uncompressed size for archive.getEntry() loads (0 = unlimited).
         * @details Zip-bomb / OOM guard applied when bulk-loading XML parts into memory.
         *          Call after open() or create(); default is unlimited for compatibility.
         */
        void                 setMaxEntryUncompressedSize(size_t maxBytes) { m_archive.setMaxEntryUncompressedSize(maxBytes); }
        [[nodiscard]] size_t maxEntryUncompressedSize() const { return m_archive.maxEntryUncompressedSize(); }

        /**
         * @brief Open an existing encrypted .xlsx package.
         * @param fileName Path to the file to open.
         * @param password The user password for decryption.
         */
        void open(std::string_view fileName, const std::string& password);

        /**
         * @brief Initialize a new .xlsx package from a built-in template.
         * @param fileName Target path for the new package.
         * @param forceOverwrite Prevents accidental data loss unless explicitly requested via XLForceOverwrite.
         */
        void create(std::string_view fileName, bool forceOverwrite = XLForceOverwrite);

        /**
         * @brief Create a new .xlsx file with the given name. Legacy interface.
         * @deprecated Use void create(std::string_view, bool) for explicit overwrite control.
         */
        [[deprecated]] void create(const std::string& fileName);

        /**
         * @brief Close the document and release underlying ZIP resources, ensuring file handles are closed properly.
         */
        void close();

        /**
         * @brief Save changes to the original file path.
         */
        void save();
        void addStreamedFile(std::string_view pathInZip, std::string_view tempFilePath);

        /**
         * @brief Validate package-level OOXML invariants before serialization.
         * @details Checks workbook presence, Content_Types overrides for managed parts,
         *          and sheet relationship targets. Invoked automatically from saveAs();
         *          may also be called by tests. Throws XLException on hard failures.
         */
        void validatePackageInvariants() const;

        /**
         * @brief Persistence to a new location.
         * @param fileName Target path.
         * @param forceOverwrite Protects existing files from being overwritten without explicit intent.
         */
        void saveAs(std::string_view fileName, bool forceOverwrite = XLForceOverwrite);

        /**
         * @brief Persistence to a new location with encryption.
         * @param fileName Target path.
         * @param password Password for encryption.
         * @param forceOverwrite Protects existing files from being overwritten.
         */
        void saveAs(std::string_view fileName, const std::string& password, bool forceOverwrite = XLForceOverwrite);

        /**
         * @brief Save the document with a new name. Legacy interface.
         * @deprecated Use void saveAs(std::string_view, bool) for explicit overwrite control.
         */
        [[deprecated]] void saveAs(const std::string& fileName);

        /**
         * @brief Access filename to uniquely identify the document in the package.
         * @return The current document's filename. [[nodiscard]] is used to prevent state-querying errors.
         */
        [[nodiscard]] std::string name() const;

        /**
         * @brief Access the full filesystem path of the current document.
         * [[nodiscard]] prevents ignoring the current path reference.
         */
        [[nodiscard]] const std::string& path() const;

        /**
         * @brief Provides access to the [Content_Types].xml file, which defines the package structure and internal part mapping.
         */
        [[nodiscard]] XLContentTypes&       contentTypes() override;
        [[nodiscard]] const XLContentTypes& contentTypes() const override;

        /**
         * @brief Provides access to custom properties (metadata) that can be set for the document.
         */
        [[nodiscard]]
        /**
         * @brief Check if the loaded document contains a VBA macro project (e.g. xl/vbaProject.bin)
         * @return true if macro project exists
         */
        bool hasMacro() const;

        /**
         * @brief Deletes the VBA macro project and all macro-related signatures/relationships from the document.
         *        This is typically used to sanitize a file before saving it as a standard .xlsx.
         */
        void deleteMacro();

        XLCustomProperties& customProperties();

        /**
         * @brief Atomic table ID generator to ensure workbook-wide uniqueness for Excel table structures.
         * [[nodiscard]] is used to enforce correct result consumption.
         */
        [[nodiscard]] uint32_t nextTableId() const override;

        /**
         * @brief Get the underlying workbook object, containing worksheets and global data state.
         * [[nodiscard]] prevents side-effect-free querying errors.
         */
        [[nodiscard]] XLWorkbook workbook() const;

        /**
         * @brief Fetch metadata property by type (e.g., Title, Creator).
         */
        [[nodiscard]] std::string property(XLProperty prop) const;

        /**
         * @brief Update metadata property. Uses string_view to allow updating from literals without temporary allocations.
         * @param prop The property to set.
         * @param value A non-owning view to the value string.
         */
        void setProperty(XLProperty prop, std::string_view value);

        /**
         * @brief Remove specific metadata property.
         */
        void deleteProperty(XLProperty theProperty);

        /**
         * @return True if the document archive is valid and properly loaded.
         */
        [[nodiscard]] explicit operator bool() const;

        /**
         * @return True if the document is active and editable.
         */
        [[nodiscard]] bool isOpen() const;

        /**
         * @brief Set the compression level for packing the document.
         * @param level Compression level (1-9). Default is 1.
         */
        void setCompressionLevel(int level);

        /**
         * @brief Get the current compression level.
         */
        int compressionLevel() const;

        /**
         * @brief Set the default author for comments and notes.
         */
        void setDefaultAuthor(const std::string& author);

        /**
         * @brief Get the default author for comments and notes.
         */
        std::string defaultAuthor() const;

        /**
         * @brief Provides access to shared document styles (fonts, fills, borders, cell formats).
         */
        [[nodiscard]] XLStyles&       styles();
        [[nodiscard]] const XLStyles& styles() const;

        /**
         * @brief Compact and deduplicate all styles across the workbook and all worksheets.
         */
        void compactStyles();

        /**
         * @brief Component presence checks, used to avoid unnecessary parsing of absent components in the package.
         * @note Also part of XLPackagePartFactory.
         */
        [[nodiscard]] bool hasSheetRelationships(uint16_t sheetXmlNo, bool isChartsheet = false) const override;
        [[nodiscard]] bool hasSheetVmlDrawing(uint16_t sheetXmlNo) const override;
        [[nodiscard]] bool hasSheetComments(uint16_t sheetXmlNo) const override;
        [[nodiscard]] bool hasSheetThreadedComments(uint16_t sheetXmlNo) const override;
        [[nodiscard]] bool hasSheetDrawing(uint16_t sheetXmlNo) const override;
        [[nodiscard]] bool hasSheetTables(uint16_t sheetXmlNo) const override;

        XLRelationships    sheetRelationships(uint16_t sheetXmlNo, bool isChartsheet = false) override;
        XLDrawing          sheetDrawing(uint16_t sheetXmlNo) override;
        XLDrawing          createDrawing() override;
        XLDrawing          drawing(std::string_view path) override;
        XLVmlDrawing       sheetVmlDrawing(uint16_t sheetXmlNo) override;
        XLComments         sheetComments(uint16_t sheetXmlNo) override;
        XLThreadedComments sheetThreadedComments(uint16_t sheetXmlNo) override;
        XLTables           sheetTables(uint16_t sheetXmlNo) override;

        XLChart createChart(XLChartType type = XLChartType::Bar) override;

        class XLPivotTable           createPivotTable();
        class XLPivotCacheDefinition createPivotCacheDefinition();
        class XLPivotCacheRecords    createPivotCacheRecords(std::string_view cacheDefPath);

        /**
         * @brief Remove a managed package XML part (archive entry, content type, in-memory XLXmlData).
         * @details Also removes the companion part relationships file under _rels when present. Used by pivot/slicer GC.
         */
        void deleteManagedXmlPart(std::string_view path);

        std::string
            createTableSlicerCache(uint32_t tableId, uint32_t tableColumnId, std::string_view name, std::string_view sourceName) override;
        std::string findOrCreateTableSlicerCache(uint32_t         tableId,
                                                 uint32_t         tableColumnId,
                                                 std::string_view name,
                                                 std::string_view sourceName) override;

        std::string createPivotSlicerCache(uint32_t         pivotCacheId,
                                           uint32_t         sheetId,
                                           std::string_view pivotTableName,
                                           std::string_view name,
                                           std::string_view sourceName) override;
        std::string findOrCreatePivotSlicerCache(uint32_t         pivotCacheId,
                                                 uint32_t         sheetId,
                                                 std::string_view pivotTableName,
                                                 std::string_view name,
                                                 std::string_view sourceName) override;

        std::string createSlicer(std::string_view name,
                                 std::string_view cacheName,
                                 std::string_view caption,
                                 std::string_view existingSlicerFile = {}) override;

        void deleteSlicerFileAndOrphanCache(const std::string& name) override;

        /**
         * @brief Insert image into the archive's media folder. Uses string_view for zero-copy data transfer.
         * @param name Filename in the archive.
         * @param data Raw image data as a non-owning view.
         * @return The internal package path to the image.
         */
        std::string addImage(std::string_view name, std::string_view data) override;
        std::string addImage(std::string_view name, gsl::span<const uint8_t> data) override;

        /**
         * @brief Fetch raw image data from the document archive (xl/media/).
         */
        [[nodiscard]] std::string getImage(std::string_view path) const override;

        XLRelationships drawingRelationships(std::string_view drawingPath) override;
        /**
         * @brief Get relationships for an arbitrary XML file (e.g. pivot tables)
         */
        XLRelationships xmlRelationships(std::string_view xmlPath) override;
        /**
         * @brief Get workbook relationships
         */
        XLRelationships& workbookRelationships() override { return m_wbkRelationships; }

        /**
         * @brief Access the low-level ZIP archive for advanced package manipulation.
         * [[nodiscard]] is used to prevent state-querying errors.
         */
        [[nodiscard]] IZipArchive&       archive() override { return m_archive; }
        [[nodiscard]] const IZipArchive& archive() const override { return m_archive; }

        // ----- XLPackageServices: managed XML parts -----

        [[nodiscard]] XLXmlData*       findXmlPart(std::string_view path, bool doNotThrow = false) override;
        [[nodiscard]] const XLXmlData* findXmlPart(std::string_view path, bool doNotThrow = false) const override;
        XLXmlData*                     emplaceXmlPart(const std::string& path, const std::string& id, XLContentType type) override;

        /**
         * @brief Access application-specific properties (metadata).
         * [[nodiscard]] is used to prevent state-querying errors.
         */
        [[nodiscard]] XLAppProperties&       appProperties() { return m_appProperties; }
        [[nodiscard]] const XLAppProperties& appProperties() const { return m_appProperties; }

        /**
         * @brief Access core document metadata properties.
         * [[nodiscard]] is used to prevent state-querying errors.
         */
        [[nodiscard]] XLProperties&       coreProperties() { return m_coreProperties; }
        [[nodiscard]] const XLProperties& coreProperties() const { return m_coreProperties; }

        /**
         * @brief Ensure worksheet names adhere to Excel's naming rules.
         */
        bool validateSheetName(std::string_view sheetName, bool throwOnInvalid = false);

        bool execCommand(const XLCommand& command);

        /**
         * @brief Execute a state-querying operation without modifying the document.
         * [[nodiscard]] is used to prevent state-querying errors.
         */
        [[nodiscard]] XLQuery execQuery(const XLQuery& query) const;
        XLQuery               execQuery(const XLQuery& query);

        // ----- Strongly-typed, zero-allocation document commands & queries -----
        void cmdSetSheetName(const std::string& sheetID, const std::string& sheetName, const std::string& newName);
        void cmdSetSheetVisibility(const std::string& sheetID, const std::string& sheetVisibility);
        void cmdSetSheetIndex(const std::string& sheetID, uint16_t sheetIndex);
        bool cmdSetSheetActive(const std::string& sheetID);
        void cmdResetCalcChain();
        void cmdSetFullCalcOnLoad();
        void cmdCheckAndFixCoreProperties();
        void cmdCheckAndFixExtendedProperties();
        void cmdCheckAndFixCustomProperties();
        void cmdAddSharedStrings();
        void cmdAddWorksheet(const std::string& sheetName, const std::string& sheetPath);
        void cmdAddChartsheet(const std::string& sheetName, const std::string& sheetPath);
        void cmdDeleteSheet(const std::string& sheetID, const std::string& sheetName);
        void cmdCloneSheet(const std::string& sheetID, const std::string& cloneName);
        void cmdAddStyles();

        [[nodiscard]] std::string   querySheetName(const std::string& sheetID) const;
        [[nodiscard]] uint16_t      querySheetIndex(const std::string& sheetID) const;
        [[nodiscard]] std::string   querySheetVisibility(const std::string& sheetID) const;
        [[nodiscard]] XLContentType querySheetType(const std::string& sheetID) const;
        [[nodiscard]] bool          querySheetIsActive(const std::string& sheetID) const;
        [[nodiscard]] std::string   querySheetRelsID(const std::string& sheetPath) const;
        [[nodiscard]] std::string   querySheetRelsTarget(const std::string& sheetID) const;
        [[nodiscard]] XLXmlData*    queryXmlData(const std::string& xmlPath) const;

        void setSavingDeclaration(XLXmlSavingDeclaration const& savingDeclaration);

        /**
         * @brief Access the workbook's central Shared String Table (SST).
         * The SST reduces file size by deduplicating text across the entire package.
         * @note Full SST (including getOrCreate / append). Prefer @ref sharedStringTable() for read-only lookups.
         */
        [[nodiscard]] const XLSharedStrings& sharedStrings() const { return m_sharedStrings; }

        /**
         * @brief Read-only SST port (index ↔ string lookups only).
         * @details Also available as XLSharedStringTable via inheritance; this alias documents intent.
         */
        [[nodiscard]] const XLSharedStringTable& sharedStringTable() const { return *this; }

        // ----- XLSharedStringTable (read-only) -----

        [[nodiscard]] int32_t          stringCount() const override;
        [[nodiscard]] int32_t          getStringIndex(std::string_view str) const override;
        [[nodiscard]] bool             stringExists(std::string_view str) const override;
        [[nodiscard]] const char*      getString(int32_t index) const override;
        [[nodiscard]] std::string_view getStringView(int32_t index) const override;

        /**
         * @brief Check if the document has a persons metadata file.
         */
        bool hasPersons() const;

        /**
         * @brief Access the persons metadata for threaded comments.
         */
        XLPersons& persons();

        /**
         * @brief Prune unused strings from the SST and reindex referencing cells.
         * Essential for minimizing file size and memory footprint in long-lived or large documents.
         */
        void cleanupSharedStrings();

        /**
         * @brief Marks the document to require formula recalculation on load.
         */
        void setFormulaNeedsRecalculation(bool status = true) { m_formulaNeedsRecalculation = status; }

        /**
         * @brief Listener for cell content changes (value or formula).
         * @details Used by XLCalculationEngine to auto-dirty the dependency graph.
         *          @p formulaChanged is true when the formula XML was modified.
         */
        using XLCellChangeListener = std::function<void(std::string_view sheetName, uint32_t row, uint16_t col, bool formulaChanged)>;

        /**
         * @brief Register a cell-change listener. @p token must be unique (e.g. `this` of the engine).
         */
        void registerCellChangeListener(const void* token, XLCellChangeListener listener);

        /**
         * @brief Remove a previously registered listener.
         */
        void unregisterCellChangeListener(const void* token);

        /**
         * @brief Notify listeners that a cell changed (value and/or formula).
         * @note Called from formula/value write paths; safe to call with empty sheetName.
         */
        void notifyCellChanged(std::string_view sheetName, uint32_t row, uint16_t col, bool formulaChanged);

    public:
        /**
         * @brief Fetch raw XML content for a specific package path.
         * Used internally for lazily loading components on demand, or for advanced testing/inspection.
         */
        [[nodiscard]] std::string extractXmlFromArchive(std::string_view path);

    protected:
        /**
         * @brief Provide access to managed XML data nodes, enabling centralized XML state management.
         * doNotThrow allows safe querying when a component's presence is uncertain.
         */
        [[nodiscard]] XLXmlData*       getXmlData(std::string_view path, bool doNotThrow = false);
        [[nodiscard]] const XLXmlData* getXmlData(std::string_view path, bool doNotThrow = false) const;
        [[nodiscard]] bool             hasXmlData(std::string_view path) const;

    public:
        /**
         * @brief Get the document-level mutex for thread-safe operations.
         */
        std::shared_mutex& mutex() const { return *m_docMutex; }

    private:
        bool        m_suppressWarnings{true};
        std::string m_filePath{};
        std::string m_defaultAuthor{"System Admin"};

        XLXmlSavingDeclaration m_xmlSavingDeclaration;

        mutable std::list<XLXmlData>                                         m_data{};
        mutable XLSharedStringsState                                         m_sharedStringsState{};
        mutable std::unique_ptr<std::shared_mutex>                           m_docMutex{std::make_unique<std::shared_mutex>()};
        mutable XLSharedStrings                                              m_sharedStrings{};
        mutable std::map<void*, std::unordered_map<uint32_t, SharedFormula>> m_sharedFormulas{};
        std::unordered_map<const void*, XLCellChangeListener>                m_cellChangeListeners{};
        std::map<std::string, std::string>                                   m_unhandledEntries{};

        bool        m_formulaNeedsRecalculation{false};
        bool        m_isEncryptedSession{false};
        std::string m_encryptionPassword{""};
        std::string m_tempDecryptedPath{""};

        XLRelationships    m_docRelationships{};
        XLRelationships    m_wbkRelationships{};
        XLContentTypes     m_contentTypes{};
        XLAppProperties    m_appProperties{};
        XLProperties       m_coreProperties{};
        XLCustomProperties m_customProperties{};
        XLStyles           m_styles{};
        XLWorkbook         m_workbook{};
        XLPersons          m_persons{};
        IZipArchive        m_archive{};
    };

    [[nodiscard]] OPENXLSX_EXPORT std::string BinaryAsHexString(gsl::span<const std::byte> data);
    [[nodiscard]] OPENXLSX_EXPORT uint16_t    ExcelPasswordHash(std::string_view password);
    [[nodiscard]] OPENXLSX_EXPORT std::string ExcelPasswordHashAsString(std::string_view password);

    [[nodiscard]] std::string getPathARelativeToPathB(std::string_view pathA, std::string_view pathB);
    [[nodiscard]] std::string eliminateDotAndDotDotFromPath(std::string_view path);

}    // namespace OpenXLSX

#ifdef _MSC_VER    // conditionally enable MSVC specific pragmas to avoid other compilers warning about unknown pragmas
#    pragma warning(pop)
#endif    // _MSC_VER

#endif    // OPENXLSX_XLDOCUMENT_HPP
