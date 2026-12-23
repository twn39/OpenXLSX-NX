/*
 * OpenXLSX-NX - Modern High-Performance C++ Excel Library
 *
 * Original work Copyright (c) 2018-2025, Kenneth Troldal Balslev and OpenXLSX contributors
 * Modified work Copyright (c) 2026, Curry Tang and OpenXLSX-NX contributors
 *
 * Distributed under the BSD 3-Clause License.
 * See LICENSE.md in the project root or https://opensource.org/licenses/BSD-3-Clause
 */

#include "XLException.hpp"
#include "XLFormulaEngine.hpp"
#include <algorithm>
#include <cctype>
#include <fast_float/fast_float.h>

namespace OpenXLSX
{

    std::vector<XLToken> XLFormulaLexer::tokenize(std::string_view formula)
    {
        std::vector<XLToken> tokens;

        // Strip leading '='
        std::size_t i = 0;
        if (!formula.empty() && formula[i] == '=') ++i;

        const auto len = formula.size();

        auto emit = [&](XLTokenKind k, std::size_t startOffset, std::size_t tokenLen, std::string text = {}, double num = 0.0, bool b = false) {
            XLToken t;
            t.kind    = k;
            t.text    = std::move(text);
            t.number  = num;
            t.boolean = b;
            t.offset  = startOffset;
            t.length  = tokenLen;
            tokens.push_back(std::move(t));
        };

        while (i < len) {
            char c = formula[i];

            // --- Whitespace ---
            if (std::isspace(static_cast<unsigned char>(c))) {
                ++i;
                continue;
            }

            std::size_t startOffset = i;

            // --- Single-quoted sheet-qualified reference: 'My ''Sheet'''!A1[:B2] ---
            if (c == '\'') {
                std::size_t scan = i + 1;
                bool        closed = false;
                while (scan < len) {
                    if (formula[scan] == '\'') {
                        ++scan;
                        if (scan < len && formula[scan] == '\'') {
                            ++scan;    // escaped single quote ''
                        }
                        else {
                            closed = true;
                            break;
                        }
                    }
                    else {
                        ++scan;
                    }
                }
                if (closed && scan < len && formula[scan] == '!') {
                    ++scan;    // consume '!'
                    std::size_t refStart = scan;
                    while (scan < len && (std::isalnum(static_cast<unsigned char>(formula[scan])) || formula[scan] == '$')) ++scan;
                    if (scan > refStart) {
                        if (scan < len && formula[scan] == ':') {
                            std::size_t afterColon = scan + 1;
                            while (afterColon < len &&
                                   (std::isalnum(static_cast<unsigned char>(formula[afterColon])) || formula[afterColon] == '$'))
                            {
                                ++afterColon;
                            }
                            if (afterColon > scan + 1) scan = afterColon;
                        }
                        i = scan;
                        emit(XLTokenKind::CellRef, startOffset, i - startOffset, std::string(formula.substr(startOffset, i - startOffset)));
                        continue;
                    }
                }
                emit(XLTokenKind::Error, startOffset, 1, "'");
                ++i;
                continue;
            }

            // --- String literal ---
            if (c == '"') {
                std::string s;
                ++i;
                while (i < len) {
                    if (formula[i] == '"') {
                        ++i;
                        if (i < len && formula[i] == '"') {
                            s += '"';
                            ++i;
                        }    // escaped quote
                        else
                            break;
                    }
                    else {
                        s += formula[i++];
                    }
                }
                emit(XLTokenKind::String, startOffset, i - startOffset, s);
                continue;
            }

            // --- Number ---
            if (std::isdigit(static_cast<unsigned char>(c)) ||
                (c == '.' && i + 1 < len && std::isdigit(static_cast<unsigned char>(formula[i + 1]))))
            {
                std::string numStr;
                while (i < len && (std::isdigit(static_cast<unsigned char>(formula[i])) || formula[i] == '.')) numStr += formula[i++];
                // Exponent
                if (i < len && (formula[i] == 'e' || formula[i] == 'E')) {
                    numStr += formula[i++];
                    if (i < len && (formula[i] == '+' || formula[i] == '-')) numStr += formula[i++];
                    while (i < len && std::isdigit(static_cast<unsigned char>(formula[i]))) numStr += formula[i++];
                }
                double val = 0.0;
                try {
                    val = std::stod(numStr);
                }
                catch (...) {
                }
                emit(XLTokenKind::Number, startOffset, i - startOffset, numStr, val);
                continue;
            }

            // --- Identifier or cell ref or bool ---
            if (std::isalpha(static_cast<unsigned char>(c)) || c == '$' || c == '_') {
                std::string ident;
                // Collect potentially qualified name: letters, digits, $, _, !
                while (i < len && (std::isalnum(static_cast<unsigned char>(formula[i])) || formula[i] == '$' || formula[i] == '_' ||
                                   formula[i] == '!' || formula[i] == '.'))
                {
                    ident += formula[i++];
                }
                // Check for range colon right after reference
                if (i < len && formula[i] == ':') {
                    // Might be a range; collect the second ref
                    std::string second;
                    std::size_t colonPos = i;
                    ++i;    // skip ':'
                    while (i < len && (std::isalnum(static_cast<unsigned char>(formula[i])) || formula[i] == '$')) second += formula[i++];
                    if (!second.empty()) { emit(XLTokenKind::CellRef, startOffset, i - startOffset, ident + ":" + second); }
                    else {
                        emit(XLTokenKind::CellRef, startOffset, colonPos - startOffset, ident);
                        emit(XLTokenKind::Colon, colonPos, 1);
                    }
                    continue;
                }

                // Boolean?
                std::string upper = ident;
                std::transform(upper.begin(), upper.end(), upper.begin(), ::toupper);
                if (upper == "TRUE") {
                    emit(XLTokenKind::Bool, startOffset, i - startOffset, ident, 1.0, true);
                    continue;
                }
                if (upper == "FALSE") {
                    emit(XLTokenKind::Bool, startOffset, i - startOffset, ident, 0.0, false);
                    continue;
                }

                // Cell reference? (letters then digits, optional $)
                // Pattern: optional$ + 1-3 letters + optional$ + 1-7 digits  (within ident already collected)
                {
                    std::size_t j = 0;
                    if (j < ident.size() && ident[j] == '$') ++j;
                    std::size_t alphaStart = j;
                    while (j < ident.size() && std::isalpha(static_cast<unsigned char>(ident[j]))) ++j;
                    std::size_t alphaCount = j - alphaStart;
                    if (j < ident.size() && ident[j] == '$') ++j;
                    std::size_t digitStart = j;
                    while (j < ident.size() && std::isdigit(static_cast<unsigned char>(ident[j]))) ++j;
                    std::size_t digitCount = j - digitStart;

                    // Check if next non-space is '(' to distinguish function from cell ref (like LOG10)
                    std::size_t nextPos = i;
                    while (nextPos < len && std::isspace(static_cast<unsigned char>(formula[nextPos]))) { ++nextPos; }
                    bool isFuncCall = (nextPos < len && formula[nextPos] == '(');

                    if (alphaCount >= 1 && alphaCount <= 3 && digitCount >= 1 && j == ident.size() && !isFuncCall) {
                        emit(XLTokenKind::CellRef, startOffset, i - startOffset, ident);
                        continue;
                    }
                    // Sheet-qualified ref like "Sheet1!A1"
                    auto bang = ident.find('!');
                    if (bang != std::string::npos) {
                        emit(XLTokenKind::CellRef, startOffset, i - startOffset, ident);
                        continue;
                    }
                }

                emit(XLTokenKind::Ident, startOffset, i - startOffset, ident);
                continue;
            }

            // --- Single or double char operators ---
            switch (c) {
                case '+':
                    emit(XLTokenKind::Plus, startOffset, 1);
                    ++i;
                    break;
                case '-':
                    emit(XLTokenKind::Minus, startOffset, 1);
                    ++i;
                    break;
                case '*':
                    emit(XLTokenKind::Star, startOffset, 1);
                    ++i;
                    break;
                case '/':
                    emit(XLTokenKind::Slash, startOffset, 1);
                    ++i;
                    break;
                case '^':
                    emit(XLTokenKind::Caret, startOffset, 1);
                    ++i;
                    break;
                case '%':
                    emit(XLTokenKind::Percent, startOffset, 1);
                    ++i;
                    break;
                case '&':
                    emit(XLTokenKind::Amp, startOffset, 1);
                    ++i;
                    break;
                case '(':
                    emit(XLTokenKind::LParen, startOffset, 1);
                    ++i;
                    break;
                case ')':
                    emit(XLTokenKind::RParen, startOffset, 1);
                    ++i;
                    break;
                case ',':
                    emit(XLTokenKind::Comma, startOffset, 1);
                    ++i;
                    break;
                case ';':
                    emit(XLTokenKind::Semicolon, startOffset, 1);
                    ++i;
                    break;
                case ':':
                    emit(XLTokenKind::Colon, startOffset, 1);
                    ++i;
                    break;
                case '{':
                    emit(XLTokenKind::LBrace, startOffset, 1);
                    ++i;
                    break;
                case '}':
                    emit(XLTokenKind::RBrace, startOffset, 1);
                    ++i;
                    break;
                case '=':
                    emit(XLTokenKind::Eq, startOffset, 1);
                    ++i;
                    break;
                case '<':
                    ++i;
                    if (i < len && formula[i] == '=') {
                        emit(XLTokenKind::Le, startOffset, 2);
                        ++i;
                    }
                    else if (i < len && formula[i] == '>') {
                        emit(XLTokenKind::NEq, startOffset, 2);
                        ++i;
                    }
                    else
                        emit(XLTokenKind::Lt, startOffset, 1);
                    break;
                case '>':
                    ++i;
                    if (i < len && formula[i] == '=') {
                        emit(XLTokenKind::Ge, startOffset, 2);
                        ++i;
                    }
                    else
                        emit(XLTokenKind::Gt, startOffset, 1);
                    break;
                default:
                    emit(XLTokenKind::Error, startOffset, 1, std::string(1, c));
                    ++i;
                    break;
            }
        }

        emit(XLTokenKind::End, i, 0);
        return tokens;
    }

    namespace
    {
        bool parsePositiveUint(std::string_view digits, uint32_t& out) noexcept
        {
            if (digits.empty() || digits.front() == '0') return false;
            uint64_t val = 0;
            for (char ch : digits) {
                if (ch < '0' || ch > '9') return false;
                val = val * 10 + static_cast<uint64_t>(ch - '0');
                if (val > 1048576ULL) return false;
            }
            if (val == 0) return false;
            out = static_cast<uint32_t>(val);
            return true;
        }

        bool isExcelA1RefName(std::string_view s) noexcept
        {
            std::size_t i = 0;
            while (i < s.size() && ((s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z'))) ++i;
            if (i == 0 || i > 3 || i == s.size()) return false;
            uint32_t col = 0;
            for (std::size_t k = 0; k < i; ++k) {
                char u = static_cast<char>(std::toupper(static_cast<unsigned char>(s[k])));
                col    = col * 26 + static_cast<uint32_t>(u - 'A' + 1);
            }
            if (col < 1 || col > 16384) return false;
            uint32_t row = 0;
            return parsePositiveUint(s.substr(i), row);
        }

        bool startsWithExcelR1C1Ref(std::string_view s) noexcept
        {
            if (s.empty()) return false;
            auto up = [](char ch) noexcept { return static_cast<char>(std::toupper(static_cast<unsigned char>(ch))); };
            if (s.size() == 1 && (up(s[0]) == 'R' || up(s[0]) == 'C')) return true;
            if (s.size() == 2 && up(s[0]) == 'R' && up(s[1]) == 'C') return true;

            auto checkPrefix = [&](std::size_t digitStart, uint32_t maxVal) noexcept -> bool {
                std::size_t j = digitStart;
                while (j < s.size() && s[j] >= '0' && s[j] <= '9') ++j;
                if (j == digitStart) return false;
                uint32_t v = 0;
                return parsePositiveUint(s.substr(digitStart, j - digitStart), v) && v <= maxVal;
            };

            if (up(s[0]) == 'R') {
                if (s.size() >= 2 && up(s[1]) == 'C' && checkPrefix(2, 16384)) return true;
                if (checkPrefix(1, 1048576)) return true;
            }
            else if (up(s[0]) == 'C') {
                if (checkPrefix(1, 16384)) return true;
            }
            return false;
        }

        bool asciiCaseInsensitiveEqual(std::string_view a, std::string_view b) noexcept
        {
            if (a.size() != b.size()) return false;
            for (std::size_t i = 0; i < a.size(); ++i) {
                if (std::toupper(static_cast<unsigned char>(a[i])) != std::toupper(static_cast<unsigned char>(b[i]))) return false;
            }
            return true;
        }

        std::string unquoteSheetPrefix(std::string_view rawPrefix)
        {
            if (rawPrefix.size() >= 2 && rawPrefix.front() == '\'' && rawPrefix.back() == '\'') {
                std::string out;
                out.reserve(rawPrefix.size() - 2);
                for (std::size_t i = 1; i + 1 < rawPrefix.size(); ++i) {
                    if (rawPrefix[i] == '\'' && i + 2 < rawPrefix.size() && rawPrefix[i + 1] == '\'') {
                        out += '\'';
                        ++i;
                    }
                    else {
                        out += rawPrefix[i];
                    }
                }
                return out;
            }
            return std::string(rawPrefix);
        }
    }    // namespace

    std::string quoteSheetNameIfNeeded(std::string_view sheetName)
    {
        if (sheetName.empty()) return {};

        bool needsQuote = false;
        auto first      = static_cast<unsigned char>(sheetName[0]);
        if (first >= 0xF0) {
            needsQuote = true;    // 4-byte UTF-8 (emoji at start)
        }
        else if (first < 0x80 && !(std::isalpha(first) || first == '_')) {
            needsQuote = true;
        }

        if (!needsQuote) {
            for (unsigned char ch : sheetName) {
                if (ch < 0x80 && !(std::isalnum(ch) || ch == '_' || ch == '.')) {
                    needsQuote = true;
                    break;
                }
            }
        }

        if (!needsQuote) {
            if (asciiCaseInsensitiveEqual(sheetName, "TRUE") || asciiCaseInsensitiveEqual(sheetName, "FALSE") ||
                isExcelA1RefName(sheetName) || startsWithExcelR1C1Ref(sheetName))
            {
                needsQuote = true;
            }
        }

        if (!needsQuote) return std::string(sheetName);

        std::string quoted;
        quoted.reserve(sheetName.size() + 4);
        quoted += '\'';
        for (char ch : sheetName) {
            if (ch == '\'') quoted += "''";
            else quoted += ch;
        }
        quoted += '\'';
        return quoted;
    }

    std::string rewriteSheetNameInFormula(std::string_view formula, std::string_view oldName, std::string_view newName)
    {
        if (formula.empty() || oldName.empty()) return std::string(formula);

        const auto        tokens    = XLFormulaLexer::tokenize(formula);
        const std::string formatted = quoteSheetNameIfNeeded(newName);

        std::string out;
        out.reserve(formula.size() + 16);
        std::size_t cursor = 0;

        for (const auto& tok : tokens) {
            if (tok.kind != XLTokenKind::CellRef || tok.length == 0) continue;
            std::string_view raw = formula.substr(tok.offset, tok.length);

            // Locate '!' outside single quotes
            std::size_t bangPos = std::string_view::npos;
            bool        inQuote = false;
            for (std::size_t k = 0; k < raw.size(); ++k) {
                if (raw[k] == '\'') {
                    if (inQuote && k + 1 < raw.size() && raw[k + 1] == '\'') {
                        ++k;
                    }
                    else {
                        inQuote = !inQuote;
                    }
                }
                else if (raw[k] == '!' && !inQuote) {
                    bangPos = k;
                    break;
                }
            }
            if (bangPos == std::string_view::npos) continue;

            std::string_view prefix = raw.substr(0, bangPos);
            // Skip external workbook references like [Book1.xlsx]Sheet1
            if (prefix.find('[') != std::string_view::npos || prefix.find(']') != std::string_view::npos) continue;

            if (asciiCaseInsensitiveEqual(unquoteSheetPrefix(prefix), oldName)) {
                out.append(formula.substr(cursor, tok.offset - cursor));
                out.append(formatted);
                cursor = tok.offset + bangPos;
            }
        }

        if (cursor == 0) return std::string(formula);
        out.append(formula.substr(cursor));
        return out;
    }

    // =============================================================================
    // Diagnostics
    // =============================================================================

    void XLFormulaDiagnosticReporter::reportError(std::string message, std::size_t offset)
    { m_diagnostics.push_back({std::move(message), offset}); }

    const std::vector<XLFormulaDiagnostic>& XLFormulaDiagnosticReporter::diagnostics() const { return m_diagnostics; }

    bool XLFormulaDiagnosticReporter::hasErrors() const { return !m_diagnostics.empty(); }

    void XLFormulaDiagnosticReporter::clear() { m_diagnostics.clear(); }

    std::string XLFormulaDiagnosticReporter::getFullReport() const
    {
        std::string report;
        for (const auto& diag : m_diagnostics) {
            if (!report.empty()) report += "\n";
            report += "Error at position " + std::to_string(diag.offset) + ": " + diag.message;
            if (!m_formula.empty()) {
                report += "\n" + m_formula + "\n";
                std::size_t caretPos = std::min(diag.offset, m_formula.size());
                report += std::string(caretPos, ' ') + "^";
            }
        }
        return report;
    }

    // =============================================================================
    // Parser helpers
    // =============================================================================

    const XLToken& XLFormulaParser::ParseContext::current() const
    {
        Expects(pos < tokens.size());
        return tokens[pos];
    }

    const XLToken& XLFormulaParser::ParseContext::peek(std::size_t offset) const
    {
        auto idx = pos + offset;
        return idx < tokens.size() ? tokens[idx] : tokens[tokens.size() - 1];    // return End if past
    }

    const XLToken& XLFormulaParser::ParseContext::consume()
    {
        const XLToken& t = current();
        if (t.kind != XLTokenKind::End) ++pos;
        return t;
    }

    bool XLFormulaParser::ParseContext::matchKind(XLTokenKind k)
    {
        if (current().kind == k) {
            consume();
            return true;
        }
        return false;
    }

    void XLFormulaParser::ParseContext::reportError(std::string message, std::size_t offset)
    {
        if (panicMode) return;
        panicMode = true;
        if (reporter) { reporter->reportError(std::move(message), offset); }
    }

    // Operator precedence (higher = binds tighter)
    int XLFormulaParser::precedence(XLTokenKind k)
    {
        switch (k) {
            case XLTokenKind::Amp:
                return 1;    // string concat
            case XLTokenKind::Eq:
            case XLTokenKind::NEq:
            case XLTokenKind::Lt:
            case XLTokenKind::Le:
            case XLTokenKind::Gt:
            case XLTokenKind::Ge:
                return 2;    // comparison
            case XLTokenKind::Plus:
            case XLTokenKind::Minus:
                return 3;    // add/sub
            case XLTokenKind::Star:
            case XLTokenKind::Slash:
                return 4;    // mul/div
            case XLTokenKind::Caret:
                return 5;    // power (right-assoc)
            default:
                return -1;    // not a binary operator
        }
    }

    bool XLFormulaParser::isRightAssoc(XLTokenKind k) { return k == XLTokenKind::Caret; }

    std::unique_ptr<XLASTNode> XLFormulaParser::parse(gsl::span<const XLToken> tokens, XLFormulaDiagnosticReporter* reporter)
    {
        ParseContext ctx{tokens, 0, reporter, false};
        auto         node = parseExpr(ctx, 0);
        if (ctx.current().kind != XLTokenKind::End) {
            ctx.reportError("Unexpected trailing token '" + ctx.current().text + "'", ctx.current().offset);
        }
        return node;
    }

    // Pratt-style expression parser
    std::unique_ptr<XLASTNode> XLFormulaParser::parseExpr(ParseContext& ctx, int minPrec)
    {
        ParseDepthGuard depthGuard(ctx);
        if (!depthGuard.isValid()) {
            auto errNode  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
            errNode->text = "#DEPTH!";
            return errNode;
        }

        auto lhs = parseUnary(ctx);
        if (!lhs) {
            auto errNode  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
            errNode->text = "#ERROR!";
            return errNode;
        }

        while (true) {
            const XLToken& op   = ctx.current();
            int            prec = precedence(op.kind);
            if (prec < minPrec) break;

            XLTokenKind opKind = op.kind;
            ctx.consume();

            int  nextPrec = isRightAssoc(opKind) ? prec : prec + 1;
            auto rhs      = parseExpr(ctx, nextPrec);

            auto binNode = std::make_unique<XLASTNode>(XLNodeKind::BinOp);
            binNode->op  = opKind;
            binNode->children.push_back(std::move(lhs));
            binNode->children.push_back(std::move(rhs));
            lhs = std::move(binNode);
        }

        return lhs;
    }

    std::unique_ptr<XLASTNode> XLFormulaParser::parseUnary(ParseContext& ctx)
    {
        ParseDepthGuard depthGuard(ctx);
        if (!depthGuard.isValid()) {
            auto errNode  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
            errNode->text = "#DEPTH!";
            return errNode;
        }

        // Unary minus
        if (ctx.current().kind == XLTokenKind::Minus) {
            ctx.consume();
            auto operand = parseUnary(ctx);
            auto node    = std::make_unique<XLASTNode>(XLNodeKind::UnaryOp);
            node->op     = XLTokenKind::Minus;
            node->children.push_back(std::move(operand));
            return node;
        }
        // Unary plus (no-op)
        if (ctx.current().kind == XLTokenKind::Plus) {
            ctx.consume();
            return parseUnary(ctx);
        }
        auto expr = parsePrimary(ctx);
        // Postfix percent
        if (ctx.current().kind == XLTokenKind::Percent) {
            ctx.consume();
            auto node = std::make_unique<XLASTNode>(XLNodeKind::UnaryOp);
            node->op  = XLTokenKind::Percent;
            node->children.push_back(std::move(expr));
            return node;
        }
        return expr;
    }

    std::unique_ptr<XLASTNode> XLFormulaParser::parsePrimary(ParseContext& ctx)
    {
        const XLToken& tok = ctx.current();

        if (tok.kind == XLTokenKind::Number) {
            ctx.consume();
            auto node    = std::make_unique<XLASTNode>(XLNodeKind::Number);
            node->number = tok.number;
            node->text   = tok.text;
            return node;
        }

        if (tok.kind == XLTokenKind::String) {
            ctx.consume();
            auto node  = std::make_unique<XLASTNode>(XLNodeKind::StringLit);
            node->text = tok.text;
            return node;
        }

        if (tok.kind == XLTokenKind::Bool) {
            ctx.consume();
            auto node     = std::make_unique<XLASTNode>(XLNodeKind::BoolLit);
            node->boolean = tok.boolean;
            if (ctx.current().kind == XLTokenKind::LParen) {
                ctx.consume();    // Eat '('
                if (ctx.current().kind == XLTokenKind::RParen) {
                    ctx.consume();    // Eat ')'
                }
            }
            return node;
        }

        if (tok.kind == XLTokenKind::CellRef) {
            ctx.consume();
            bool isRange = (tok.text.find(':') != std::string::npos);
            auto node    = std::make_unique<XLASTNode>(isRange ? XLNodeKind::Range : XLNodeKind::CellRef);
            node->text   = tok.text;
            return node;
        }

        if (tok.kind == XLTokenKind::Ident) {
            std::string name = tok.text;
            ctx.consume();
            // Function call?
            if (ctx.current().kind == XLTokenKind::LParen) { return parseFuncCall(std::move(name), ctx); }
            // Named range / constant treated as cell ref (engine will try resolver)
            auto node  = std::make_unique<XLASTNode>(XLNodeKind::CellRef);
            node->text = name;
            return node;
        }

        if (tok.kind == XLTokenKind::LParen) {
            ctx.consume();
            auto inner = parseExpr(ctx, 0);
            if (ctx.current().kind == XLTokenKind::RParen) {
                ctx.consume();
                ctx.panicMode = false;
            }
            else {
                ctx.reportError("Missing closing parenthesis ')'", ctx.current().offset);
            }
            return inner;
        }

        // Excel array constant: {1,2;3,4}  (comma = column, semicolon = row)
        if (tok.kind == XLTokenKind::LBrace) {
            ctx.consume();
            auto        node    = std::make_unique<XLASTNode>(XLNodeKind::ArrayLit);
            std::size_t rows    = 0;
            std::size_t cols    = 0;
            std::size_t curCols = 0;

            auto finishRow = [&]() {
                if (curCols == 0) return;
                if (cols == 0)
                    cols = curCols;
                else if (curCols != cols) {
                    ctx.reportError("Array constant rows must have the same length", ctx.current().offset);
                }
                ++rows;
                curCols = 0;
            };

            if (ctx.current().kind != XLTokenKind::RBrace && ctx.current().kind != XLTokenKind::End) {
                while (ctx.current().kind != XLTokenKind::RBrace && ctx.current().kind != XLTokenKind::End) {
                    // Array constants: numbers, strings, bools, unary +/- (via parseUnary)
                    node->children.push_back(parseUnary(ctx));
                    ++curCols;
                    if (ctx.current().kind == XLTokenKind::Comma) {
                        ctx.consume();
                        continue;
                    }
                    if (ctx.current().kind == XLTokenKind::Semicolon) {
                        ctx.consume();
                        finishRow();
                        continue;
                    }
                    break;
                }
                finishRow();
            }
            if (ctx.current().kind == XLTokenKind::RBrace) {
                ctx.consume();
                ctx.panicMode = false;
            }
            else {
                ctx.reportError("Missing closing '}' for array constant", ctx.current().offset);
            }
            if (rows == 0) {
                rows = 1;
                cols = 0;
            }
            node->number = static_cast<double>(rows);
            node->text   = std::to_string(cols);
            return node;
        }

        if (tok.kind == XLTokenKind::Comma || tok.kind == XLTokenKind::Semicolon || tok.kind == XLTokenKind::RParen ||
            tok.kind == XLTokenKind::RBrace)
        {
            // Omitted argument or empty primary (e.g. FUNC(a,,b) or FUNC())
            // Return an empty ErrorLit without reporting error, and do NOT consume it
            auto node  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
            node->text = "";
            return node;
        }

        if (tok.kind == XLTokenKind::Error) {
            if (tok.text != "{" && tok.text != "}" && tok.text != ";") {
                ctx.reportError("Invalid character '" + tok.text + "'", tok.offset);
            }
            auto node  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
            node->text = tok.text;
            ctx.consume();
            return node;
        }

        if (tok.kind == XLTokenKind::End) {
            ctx.reportError("Unexpected end of expression", tok.offset);
            auto node  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
            node->text = "#VALUE!";
            return node;
        }

        // Any other unexpected token (e.g. operators)
        ctx.reportError("Expected operand, found '" + tok.text + "'", tok.offset);
        auto node  = std::make_unique<XLASTNode>(XLNodeKind::ErrorLit);
        node->text = "#VALUE!";
        ctx.consume();
        return node;
    }

    std::unique_ptr<XLASTNode> XLFormulaParser::parseFuncCall(std::string name, ParseContext& ctx)
    {
        Expects(ctx.current().kind == XLTokenKind::LParen);
        ctx.consume();    // eat '('

        auto node = std::make_unique<XLASTNode>(XLNodeKind::FuncCall);
        // Store function name as uppercase; strip Excel future-function prefixes (_xlfn. / _xlws.)
        std::transform(name.begin(), name.end(), name.begin(), ::toupper);
        auto stripPrefix = [](std::string& n, const char* prefix) {
            const std::size_t len = std::char_traits<char>::length(prefix);
            if (n.size() > len && n.compare(0, len, prefix) == 0) n.erase(0, len);
        };
        stripPrefix(name, "_XLFN.");
        stripPrefix(name, "_XLWS.");
        node->text          = std::move(name);
        node->isRefFunction = (node->text == "INDIRECT" || node->text == "OFFSET");
        node->funcImpl      = XLFormulaEngine::findBuiltin(node->text);

        // Parse argument list (comma or semicolon separated)
        while (ctx.current().kind != XLTokenKind::RParen && ctx.current().kind != XLTokenKind::End) {
            node->children.push_back(parseExpr(ctx, 0));
            if (ctx.current().kind == XLTokenKind::Comma || ctx.current().kind == XLTokenKind::Semicolon) {
                ctx.consume();
                ctx.panicMode = false;
            }
            else {
                break;
            }
        }
        if (ctx.current().kind == XLTokenKind::RParen) {
            ctx.consume();
            ctx.panicMode = false;
        }
        else {
            ctx.reportError("Missing closing parenthesis ')' for function '" + node->text + "'", ctx.current().offset);
        }
        return node;
    }

    // =============================================================================
    // Range expansion helper
    // =============================================================================

    XLFormulaArg XLFormulaEngine::expandRange(std::string_view rangeRef, const XLCellResolver& resolver)
    {
        if (!resolver) return XLFormulaArg();

        auto colonPos = rangeRef.find(':');
        if (colonPos == std::string_view::npos) {
            // Single cell — construct a 1x1 LazyRange to preserve position metadata (for ROW/COLUMN)
            std::string refStr(rangeRef);
            // Strip sheet prefix if any
            std::string sheetPart;
            auto        bang = refStr.find('!');
            if (bang != std::string::npos) {
                sheetPart = refStr.substr(0, bang);
                refStr    = refStr.substr(bang + 1);
            }
            // Strip $
            refStr.erase(std::remove(refStr.begin(), refStr.end(), '$'), refStr.end());
            try {
                XLCellReference cr(refStr);
                uint32_t        r = cr.row();
                uint16_t        c = cr.column();
                return XLFormulaArg(r, r, c, c, std::move(sheetPart), &resolver);
            }
            catch (...) {
                // Not a valid cell ref (e.g. named range) — fall back to resolver
                return XLFormulaArg(resolver(rangeRef));
            }
        }

        std::string startRef(rangeRef.substr(0, colonPos));
        std::string endRef(rangeRef.substr(colonPos + 1));

        std::string sheetName;
        auto        exclPos = startRef.find('!');
        if (exclPos != std::string::npos) {
            sheetName = startRef.substr(0, exclPos);
            startRef  = startRef.substr(exclPos + 1);
        }

        auto endExclPos = endRef.find('!');
        if (endExclPos != std::string::npos) { endRef = endRef.substr(endExclPos + 1); }

        // Strip optional absolute markers
        auto stripDollar = [](std::string& s) { s.erase(std::remove(s.begin(), s.end(), '$'), s.end()); };
        stripDollar(startRef);
        stripDollar(endRef);

        try {
            auto     startCell = XLCellReference(startRef);
            auto     endCell   = XLCellReference(endRef);
            uint32_t r1 = startCell.row(), r2 = endCell.row();
            uint16_t c1 = startCell.column(), c2 = endCell.column();
            if (r1 > r2) std::swap(r1, r2);
            if (c1 > c2) std::swap(c1, c2);

            return XLFormulaArg(r1, r2, c1, c2, std::move(sheetName), &resolver);
        }
        catch (...) {
            XLCellValue err;
            err.setError("#REF!");
            return XLFormulaArg(std::move(err));
        }
    }

    // =============================================================================
    // Evaluator – expandArg
    // =============================================================================

}    // namespace OpenXLSX
