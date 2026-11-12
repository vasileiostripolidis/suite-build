// Δημιουργία του επεξεργαστή. Οι αντιδράσεις στα γεγονότα του ορίζονται από τα modules της διεπαφής μέσω του `hooks`.
import { Editor } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { TextStyleKit, TextStyle } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import { TableKit } from '@tiptap/extension-table';
import { TaskList, TaskItem } from '@tiptap/extension-list';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { CharacterCount, Placeholder } from '@tiptap/extensions';
import { PaginationPlus } from '../editor/pagination/PaginationPlus.js';
import { PageLayout } from '../editor/pagelayout.js';
import { MultiSelection } from '../editor/multisel.js';
import { Subdocument } from '../editor/subdoc.js';

import { $, store, setEditor } from './context.js';
import { Search } from '../editor/search.js';
import { Insertion, Deletion, TrackChanges, FormatChange, StructureChanges } from '../editor/track-changes.js';
import { Comment } from '../editor/comments.js';
import { Columns, PageBreak, ColumnBreak } from '../editor/layout.js';
import { TableOfContents } from '../editor/toc.js';
import { TableExtra, ParagraphFormat, CharFormat, ParagraphExtra, PageLayoutAttr } from '../editor/formatting.js';
import { Equation, TextBox, Bookmark, imageExtension } from '../editor/objects.js';
import { ActiveX } from '../editor/activex.js';
import { Footnote, Citation, Bibliography, TableOfFigures, IndexEntry, IndexList, AuthoritiesList } from '../editor/references.js';
import { DocField, MergeField } from '../editor/fields.js';
import { AutoCorrect, ProofingAttrs } from '../editor/autocorrect.js';
import { ExtraFormat, Ruby } from '../editor/extras.js';
import { TabStops } from '../editor/tabstops.js';
import { OnlineVideo, FileObject } from '../editor/media.js';
import { ContentControl, RepeatSection, RepeatItem } from '../editor/contentcontrol.js';
import { PartBAttrs } from '../editor/partb.js';
import { Sheet } from '../editor/sheet.js';
import { OutlineFold, Syllables } from '../editor/viewext.js';

/** update, selection, transaction, headerClick, footerClick */
export const hooks = {};

export const editor = new Editor({
  element: $('#editor'),
  extensions: [
    StarterKit.configure({ link: { openOnClick: false, autolink: true, HTMLAttributes: { rel: 'noopener', target: null } } }),
    TextStyleKit.configure({ lineHeight: false, textStyle: false }),
    // span χωρίς style αλλά με δικά μας data-* (στυλ χαρακτήρα, περίγραμμα, περίβλημα κ.λπ.) πρέπει επίσης να αναγνωρίζονται
    TextStyle.extend({ parseHTML() { return [...(this.parent?.() || []), { tag: 'span[data-cstyle]' }, { tag: 'span[data-cborder]' }, { tag: 'span[data-cshade]' }, { tag: 'span[data-enclose]' }, { tag: 'span[data-two-lines]' }, { tag: 'span[data-combine]' }, { tag: 'span[data-fit]' }, { tag: 'span[data-underline]' }, { tag: 'span[data-dstrike]' }, { tag: 'span[data-hidden]' }, { tag: 'span[data-effect]' }]; } }),
    TextAlign.configure({ types: ['heading', 'paragraph'] }),
    Highlight.configure({ multicolor: true }),
    imageExtension(Image),
    ActiveX,
    TableKit.configure({ table: { resizable: true } }),
    TaskList, TaskItem.configure({ nested: true }),
    Subscript, Superscript,
    CharacterCount,
    Placeholder.configure({ placeholder: '' }),
    PaginationPlus.configure({
      pageWidth: 794, pageHeight: 1123, pageGap: 28, pageGapBorderSize: 0, pageGapBorderColor: 'transparent',
      pageBreakBackground: 'var(--bg)', marginTop: 48, marginBottom: 48, marginLeft: 96, marginRight: 96,
      contentMarginTop: 30, contentMarginBottom: 30, headerLeft: '', headerRight: '', footerLeft: '', footerRight: '',
      onHeaderClick: (e) => hooks.headerClick?.(e), onFooterClick: (e) => hooks.footerClick?.(e),
    }),
    PageLayout, MultiSelection, PageBreak, ParagraphFormat, Search,
    Insertion, Deletion, TrackChanges, FormatChange, StructureChanges, Comment, Footnote, Columns, TableOfContents,
    CharFormat, ParagraphExtra, Equation, TextBox, ColumnBreak, Bookmark, Citation, Bibliography, TableOfFigures, TableExtra,
    IndexEntry, IndexList, AuthoritiesList, DocField, MergeField, AutoCorrect, PageLayoutAttr, ExtraFormat, Ruby, TabStops, OnlineVideo, FileObject, Sheet, OutlineFold, Syllables, ContentControl, RepeatSection, RepeatItem, Subdocument, ProofingAttrs, PartBAttrs,
  ],
  content: '<p></p>',
  autofocus: true,
  editorProps: { attributes: { spellcheck: String(store.get('spell', true)), lang: 'el' } },
  onUpdate: (p) => hooks.update?.(p),
  onSelectionUpdate: (p) => hooks.selection?.(p),
  onTransaction: (p) => hooks.transaction?.(p),
});
editor.storage.trackChanges.author = store.get('user', 'Χρήστης');
setEditor(editor);
