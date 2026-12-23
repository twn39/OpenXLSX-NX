/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#ifndef OPENXLSX_XLCOMMENTS_HPP
#define OPENXLSX_XLCOMMENTS_HPP

// ===== External Includes ===== //
#include <array>
#include <cstdint>          // uint8_t, uint16_t, uint32_t
#include <ostream>          // std::basic_ostream
#include <unordered_map>    // std::unordered_map

// ===== OpenXLSX Includes ===== //
#include "OpenXLSX-Exports.hpp"
// #include "XLDocument.hpp"
#include "XLDrawing.hpp"    // XLVmlDrawing
#include "XLException.hpp"
#include "XLRichText.hpp"
#include "XLXmlData.hpp"
#include "XLXmlFile.hpp"

namespace OpenXLSX
{
    /**
     * @brief An encapsulation of a comment element
     */
    class OPENXLSX_EXPORT XLComment
    {
    public:
        XLComment() = delete;    // do not allow default constructor (for now) - could still be constructed with an empty XMLNode

        /**
         * @brief Constructor. New items should only be created through an XLComments object.
         * @param node An XMLNode object with the comment XMLNode. If no input is provided, a null node is used.
         */
        explicit XLComment(XMLNode node);

        /**
         * @brief Copy Constructor.
         * @param other Object to be copied.
         */
        XLComment(const XLComment& other) = default;

        /**
         * @brief Move Constructor.
         * @param other Object to be moved.
         */
        XLComment(XLComment&& other) noexcept = default;
        ~XLComment()                          = default;

        /**
         * @brief Copy assignment operator.
         * @param other Right hand side of assignment operation.
         * @return A reference to the lhs object.
         */
        XLComment& operator=(const XLComment& other) = default;

        /**
         * @brief Move assignment operator.
         * @param other Right hand side of assignment operation.
         * @return A reference to lhs object.
         */
        XLComment& operator=(XLComment&& other) noexcept = default;

        /**
         * @brief Test if XLComment is linked to valid XML
         * @return true if comment was constructed on a valid XML node, otherwise false
         */
        bool        valid() const;
        std::string ref() const;    // the cell reference of the comment
        std::string text() const;
        XLRichText  richText() const;
        uint16_t    authorId() const;
        XLComment&  setText(const std::string& newText);
        XLComment&  setRichText(const XLRichText& richText);
        XLComment&  setAuthorId(uint16_t newAuthorId);

        // /**
        //  * @brief Return a string summary of the comment properties
        //  * @return string with info about the comment object
        //  */
        // std::string summary() const;

    private:
        mutable XMLNode m_commentNode; /**< An XMLNode object with the comment item */
    };

    /**
     * @brief The XLComments class is the base class for worksheet comments
     */
    class OPENXLSX_EXPORT XLComments : public XLXmlFile
    {
        friend class XLWorksheet;    // for access to XLXmlFile::getXmlPath
    public:
        /**
         * @brief Constructor
         */
        XLComments();

        /**
         * @brief The constructor.
         * @param xmlData the source XML of the comments file
         */
        explicit XLComments(XLXmlData* xmlData);

        /**
         * @brief The copy constructor.
         * @param other The object to be copied.
         */
        XLComments(const XLComments& other) = default;

        /**
         * @brief
         * @param other
         */
        XLComments(XLComments&& other) noexcept = default;

        /**
         * @brief The destructor
         * @note The default destructor is used, since cleanup of pointer data members is not required.
         */
        ~XLComments() = default;

        /**
         * @brief
         * @param other
         * @return
         */
        XLComments& operator=(XLComments&& other) noexcept = default;

        /**
         * @brief Assignment operator
         * @return A reference to the new object.
         */
        XLComments& operator=(const XLComments& other) = default;

        /**
         * @brief associate the worksheet's VML drawing object with the comments so it can be modified from here
         * @param vmlDrawing the worksheet's previously created XLVmlDrawing object
         * @return true upon success
         */
        bool setVmlDrawing(const XLVmlDrawing& vmlDrawing);

    private:
        XMLNode authorNode(uint16_t index) const;
        XMLNode commentNode(size_t index) const;
        XMLNode commentNode(const std::string& cellRef) const;
        void    setupVmlShape(const std::string& cellRef,
                              uint32_t           destRow,
                              uint16_t           destCol,
                              bool               newCommentCreated,
                              uint16_t           widthCols  = 4,
                              uint16_t           heightRows = 6);

    public:
        uint16_t authorCount() const;

        std::string author(uint16_t index) const;

        bool deleteAuthor(uint16_t index);

        uint16_t addAuthor(const std::string& authorName);

        /**
         * @brief get the amount of comments
         * @return the amount of comments for the worksheet
         */
        size_t count() const;

        uint16_t authorId(const std::string& cellRef) const;

        bool deleteComment(const std::string& cellRef);

        /**
         * @brief get a comment by its index in the comment list
         * @param index the index of the comment as per XML sequence, no guarantee about cell reference being in sequence
         * @return the comment at index - will throw if index is out of bounds (>=count())
         */
        XLComment get(size_t index) const;

        /**
         * @brief get the comment (if any) for the referenced cell
         * @param cellRef the cell address to check
         * @return the comment for this cell - an empty string if no comment is set
         */
        std::string get(std::string const& cellRef) const;

        /**
         * @brief set the comment for the referenced cell
         * @param cellRef the cell address to set
         * @param comment set this text as comment for the cell
         * @param authorId_ set this author (underscore to avoid conflict with function name)
         * @param widthCols width of the comment box in columns
         * @param heightRows height of the comment box in rows
         * @return true upon success, false on failure
         */
        bool set(std::string const& cellRef,
                 std::string const& comment,
                 uint16_t           authorId_  = 0,
                 uint16_t           widthCols  = 4,
                 uint16_t           heightRows = 6);

        /**
         * @brief set the comment for the referenced cell, automatically adding the author if not exists
         * @param cellRef the cell address to set
         * @param comment set this text as comment for the cell
         * @param authorName set this author name
         * @param widthCols width of the comment box in columns
         * @param heightRows height of the comment box in rows
         * @return true upon success, false on failure
         */
        bool set(std::string const& cellRef,
                 std::string const& comment,
                 std::string const& authorName,
                 uint16_t           widthCols  = 4,
                 uint16_t           heightRows = 6);

        /**
         * @brief set the rich text comment for the referenced cell
         * @param cellRef the cell address to set
         * @param richText set this rich text as comment for the cell
         * @param authorId_ set this author (underscore to avoid conflict with function name)
         * @param widthCols width of the comment box in columns
         * @param heightRows height of the comment box in rows
         * @return true upon success, false on failure
         */
        bool setRichText(std::string const& cellRef,
                         const XLRichText&  richText,
                         uint16_t           authorId_  = 0,
                         uint16_t           widthCols  = 4,
                         uint16_t           heightRows = 6);

        /**
         * @brief set the rich text comment for the referenced cell, automatically adding the author if not exists
         * @param cellRef the cell address to set
         * @param richText set this rich text as comment for the cell
         * @param authorName set this author name
         * @param widthCols width of the comment box in columns
         * @param heightRows height of the comment box in rows
         * @return true upon success, false on failure
         */
        bool setRichText(std::string const& cellRef,
                         const XLRichText&  richText,
                         std::string const& authorName,
                         uint16_t           widthCols  = 4,
                         uint16_t           heightRows = 6);

        /**
         * @brief get the XLShape object for this comment
         */
        XLShape shape(std::string const& cellRef);

        /**
         * @brief Set the visibility of the comment shape
         * @param cellRef the cell address
         * @param visible true to show the comment, false to hide
         * @return true upon success
         */
        bool setVisible(std::string const& cellRef, bool visible);

        /**
         * @brief Shift comment references and VML anchors on worksheet row/column insert or delete.
         */
        void shiftRefs(int32_t rowDelta, int32_t colDelta, uint32_t fromRow, uint16_t fromCol);

        /**
         * @brief Print the XML contents of this XLComments instance using the underlying XMLNode print function
         */
        void print(std::basic_ostream<char>& ostr) const;

    private:
        XMLNode                                          m_authors{};
        XMLNode                                          m_commentList{};
        XLVmlDrawing                                     m_vmlDrawing;
        mutable std::unordered_map<std::string, XMLNode> m_commentMap{};
        mutable XMLNode m_hintNode{};    // the last comment XML Node accessed by index is stored here, if any - will be reset when comments
                                         // are inserted or deleted
        mutable size_t m_hintIndex{0};    // this has the index at which m_hintNode was accessed, only valid if not m_hintNode.empty()
        static constexpr std::array<std::string_view, 2> m_nodeOrder = {// comments XML node required child sequence
                                                                        "authors",
                                                                        "commentList"};
    };
}    // namespace OpenXLSX

#endif    // OPENXLSX_XLCOMMENTS_HPP
