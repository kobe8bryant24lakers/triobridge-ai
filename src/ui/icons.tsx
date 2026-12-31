// Fluent System Icons (MIT), 16 and 20 Regular (and a filled star), from the headless modules:
// no CSS-in-JS runtime, and only the icons named here reach the bundle.
// The exports keep the names the components already used.
import type { ReactElement, SVGAttributes } from 'react';
import type { FluentIcon } from '@fluentui/react-icons/headless';
import { Add16Regular, Add20Regular } from '@fluentui/react-icons/headless/svg/add';
import {
  ArrowClockwise16Regular,
  ArrowClockwise20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-clockwise';
import {
  ArrowCounterclockwise16Regular,
  ArrowCounterclockwise20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-counterclockwise';
import {
  ArrowDown16Regular,
  ArrowDown20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-down';
import {
  ArrowDownload16Regular,
  ArrowDownload20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-download';
import {
  ArrowLeft16Regular,
  ArrowLeft20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-left';
import {
  ArrowRight16Regular,
  ArrowRight20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-right';
import {
  ArrowUndo16Regular,
  ArrowUndo20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-undo';
import { ArrowUp16Regular, ArrowUp20Regular } from '@fluentui/react-icons/headless/svg/arrow-up';
import {
  ArrowUpload16Regular,
  ArrowUpload20Regular,
} from '@fluentui/react-icons/headless/svg/arrow-upload';
import {
  BoardSplit16Regular,
  BoardSplit20Regular,
} from '@fluentui/react-icons/headless/svg/board-split';
import { BookOpen16Regular, BookOpen20Regular } from '@fluentui/react-icons/headless/svg/book-open';
import { Chat16Regular, Chat20Regular } from '@fluentui/react-icons/headless/svg/chat';
import { ChatAdd16Regular, ChatAdd20Regular } from '@fluentui/react-icons/headless/svg/chat-add';
import {
  Checkmark16Regular,
  Checkmark20Regular,
} from '@fluentui/react-icons/headless/svg/checkmark';
import {
  CheckmarkCircle16Regular,
  CheckmarkCircle20Regular,
} from '@fluentui/react-icons/headless/svg/checkmark-circle';
import {
  ChevronDown16Regular,
  ChevronDown20Regular,
} from '@fluentui/react-icons/headless/svg/chevron-down';
import {
  ChevronLeft16Regular,
  ChevronLeft20Regular,
} from '@fluentui/react-icons/headless/svg/chevron-left';
import {
  ChevronRight16Regular,
  ChevronRight20Regular,
} from '@fluentui/react-icons/headless/svg/chevron-right';
import { Color16Regular, Color20Regular } from '@fluentui/react-icons/headless/svg/color';
import { Copy16Regular, Copy20Regular } from '@fluentui/react-icons/headless/svg/copy';
import {
  DataTrending16Regular,
  DataTrending20Regular,
} from '@fluentui/react-icons/headless/svg/data-trending';
import { Delete16Regular, Delete20Regular } from '@fluentui/react-icons/headless/svg/delete';
import {
  DesignIdeas16Regular,
  DesignIdeas20Regular,
} from '@fluentui/react-icons/headless/svg/design-ideas';
import { Dismiss16Regular, Dismiss20Regular } from '@fluentui/react-icons/headless/svg/dismiss';
import {
  DocumentAdd16Regular,
  DocumentAdd20Regular,
} from '@fluentui/react-icons/headless/svg/document-add';
import {
  DocumentArrowLeft16Regular,
  DocumentArrowLeft20Regular,
} from '@fluentui/react-icons/headless/svg/document-arrow-left';
import {
  DocumentCheckmark16Regular,
  DocumentCheckmark20Regular,
} from '@fluentui/react-icons/headless/svg/document-checkmark';
import {
  DocumentEdit16Regular,
  DocumentEdit20Regular,
} from '@fluentui/react-icons/headless/svg/document-edit';
import {
  DocumentTable16Regular,
  DocumentTable20Regular,
} from '@fluentui/react-icons/headless/svg/document-table';
import {
  DocumentText16Regular,
  DocumentText20Regular,
} from '@fluentui/react-icons/headless/svg/document-text';
import { Edit16Regular, Edit20Regular } from '@fluentui/react-icons/headless/svg/edit';
import {
  ErrorCircle16Regular,
  ErrorCircle20Regular,
} from '@fluentui/react-icons/headless/svg/error-circle';
import { Eye16Regular, Eye20Regular } from '@fluentui/react-icons/headless/svg/eye';
import { EyeOff16Regular, EyeOff20Regular } from '@fluentui/react-icons/headless/svg/eye-off';
import {
  FolderOpen16Regular,
  FolderOpen20Regular,
} from '@fluentui/react-icons/headless/svg/folder-open';
import { Info16Regular, Info20Regular } from '@fluentui/react-icons/headless/svg/info';
import { Key16Regular, Key20Regular } from '@fluentui/react-icons/headless/svg/key';
import {
  LocalLanguage16Regular,
  LocalLanguage20Regular,
} from '@fluentui/react-icons/headless/svg/local-language';
import {
  MathFormula16Regular,
  MathFormula20Regular,
} from '@fluentui/react-icons/headless/svg/math-formula';
import {
  MoreHorizontal16Regular,
  MoreHorizontal20Regular,
} from '@fluentui/react-icons/headless/svg/more-horizontal';
import {
  PlugConnected16Regular,
  PlugConnected20Regular,
} from '@fluentui/react-icons/headless/svg/plug-connected';
import { ScanText16Regular, ScanText20Regular } from '@fluentui/react-icons/headless/svg/scan-text';
import { Search16Regular, Search20Regular } from '@fluentui/react-icons/headless/svg/search';
import { Send16Regular, Send20Regular } from '@fluentui/react-icons/headless/svg/send';
import { Settings16Regular, Settings20Regular } from '@fluentui/react-icons/headless/svg/settings';
import {
  ShieldCheckmark16Regular,
  ShieldCheckmark20Regular,
} from '@fluentui/react-icons/headless/svg/shield-checkmark';
import { Resize16Regular, Resize20Regular } from '@fluentui/react-icons/headless/svg/resize';
import {
  SlideMultiple16Regular,
  SlideMultiple20Regular,
} from '@fluentui/react-icons/headless/svg/slide-multiple';
import {
  SlideText16Regular,
  SlideText20Regular,
} from '@fluentui/react-icons/headless/svg/slide-text';
import {
  SlideTextEdit16Regular,
  SlideTextEdit20Regular,
} from '@fluentui/react-icons/headless/svg/slide-text-edit';
import { Sparkle16Regular, Sparkle20Regular } from '@fluentui/react-icons/headless/svg/sparkle';
import {
  SpinnerIos16Regular,
  SpinnerIos20Regular,
} from '@fluentui/react-icons/headless/svg/spinner-ios';
import { Stop16Regular, Stop20Regular } from '@fluentui/react-icons/headless/svg/stop';
import { Table16Regular, Table20Regular } from '@fluentui/react-icons/headless/svg/table';
import { TableAdd16Regular, TableAdd20Regular } from '@fluentui/react-icons/headless/svg/table-add';
import {
  TaskListSquareLtr16Regular,
  TaskListSquareLtr20Regular,
} from '@fluentui/react-icons/headless/svg/task-list-square-ltr';
import {
  TextBulletListLtr16Regular,
  TextBulletListLtr20Regular,
} from '@fluentui/react-icons/headless/svg/text-bullet-list-ltr';
import { TextFont16Regular, TextFont20Regular } from '@fluentui/react-icons/headless/svg/text-font';
import {
  TextNumberListLtr16Regular,
  TextNumberListLtr20Regular,
} from '@fluentui/react-icons/headless/svg/text-number-list-ltr';
import {
  Translate16Regular,
  Translate20Regular,
} from '@fluentui/react-icons/headless/svg/translate';
import { Warning16Regular, Warning20Regular } from '@fluentui/react-icons/headless/svg/warning';
import { History16Regular, History20Regular } from '@fluentui/react-icons/headless/svg/history';
import {
  Star16Filled,
  Star16Regular,
  Star20Filled,
  Star20Regular,
} from '@fluentui/react-icons/headless/svg/star';

export type IconProps = Omit<SVGAttributes<SVGElement>, 'width' | 'height'> & { size?: number };
export type Icon = (props: IconProps) => ReactElement;

/** One icon in two artworks: 16px below a size of 18, 20px from 18. */
function fluentIcon(Icon16: FluentIcon, Icon20: FluentIcon): Icon {
  return function SizedIcon({ size = 16, ...props }: IconProps) {
    const Artwork = size >= 18 ? Icon20 : Icon16;
    return <Artwork {...props} />;
  };
}

export const AlertCircle = fluentIcon(ErrorCircle16Regular, ErrorCircle20Regular);
export const ArrowDown = fluentIcon(ArrowDown16Regular, ArrowDown20Regular);
export const ArrowDownToLine = fluentIcon(ArrowDownload16Regular, ArrowDownload20Regular);
export const ArrowLeft = fluentIcon(ArrowLeft16Regular, ArrowLeft20Regular);
export const ArrowRight = fluentIcon(ArrowRight16Regular, ArrowRight20Regular);
export const ArrowUp = fluentIcon(ArrowUp16Regular, ArrowUp20Regular);
export const BookOpen = fluentIcon(BookOpen16Regular, BookOpen20Regular);
export const BulletList = fluentIcon(TextBulletListLtr16Regular, TextBulletListLtr20Regular);
export const ChatAdd = fluentIcon(ChatAdd16Regular, ChatAdd20Regular);
export const Check = fluentIcon(Checkmark16Regular, Checkmark20Regular);
export const CheckCheck = fluentIcon(CheckmarkCircle16Regular, CheckmarkCircle20Regular);
export const ChevronDown = fluentIcon(ChevronDown16Regular, ChevronDown20Regular);
export const ChevronLeft = fluentIcon(ChevronLeft16Regular, ChevronLeft20Regular);
export const ChevronRight = fluentIcon(ChevronRight16Regular, ChevronRight20Regular);
export const Copy = fluentIcon(Copy16Regular, Copy20Regular);
export const Download = fluentIcon(ArrowDownload16Regular, ArrowDownload20Regular);
export const Eye = fluentIcon(Eye16Regular, Eye20Regular);
export const EyeOff = fluentIcon(EyeOff16Regular, EyeOff20Regular);
export const FileCheck2 = fluentIcon(DocumentCheckmark16Regular, DocumentCheckmark20Regular);
export const FileInput = fluentIcon(DocumentArrowLeft16Regular, DocumentArrowLeft20Regular);
export const FilePenLine = fluentIcon(DocumentEdit16Regular, DocumentEdit20Regular);
export const FilePlus2 = fluentIcon(DocumentAdd16Regular, DocumentAdd20Regular);
export const FileTable = fluentIcon(DocumentTable16Regular, DocumentTable20Regular);
export const FileText = fluentIcon(DocumentText16Regular, DocumentText20Regular);
export const FolderOpen = fluentIcon(FolderOpen16Regular, FolderOpen20Regular);
export const Formula = fluentIcon(MathFormula16Regular, MathFormula20Regular);
export const Grid2X2 = fluentIcon(Table16Regular, Table20Regular);
export const History = fluentIcon(History16Regular, History20Regular);
export const Info = fluentIcon(Info16Regular, Info20Regular);
export const KeyRound = fluentIcon(Key16Regular, Key20Regular);
export const Languages = fluentIcon(LocalLanguage16Regular, LocalLanguage20Regular);
export const ListChecks = fluentIcon(TaskListSquareLtr16Regular, TaskListSquareLtr20Regular);
export const ListOrdered = fluentIcon(TextNumberListLtr16Regular, TextNumberListLtr20Regular);
export const LoaderCircle = fluentIcon(SpinnerIos16Regular, SpinnerIos20Regular);
export const MessageCircle = fluentIcon(Chat16Regular, Chat20Regular);
export const MoreHorizontal = fluentIcon(MoreHorizontal16Regular, MoreHorizontal20Regular);
export const Palette = fluentIcon(Color16Regular, Color20Regular);
export const PanelsTopLeft = fluentIcon(BoardSplit16Regular, BoardSplit20Regular);
export const DesignIdeas = fluentIcon(DesignIdeas16Regular, DesignIdeas20Regular);
export const Pencil = fluentIcon(Edit16Regular, Edit20Regular);
export const PencilLine = fluentIcon(Edit16Regular, Edit20Regular);
export const Plus = fluentIcon(Add16Regular, Add20Regular);
export const Presentation = fluentIcon(SlideText16Regular, SlideText20Regular);
export const RefreshCw = fluentIcon(ArrowClockwise16Regular, ArrowClockwise20Regular);
export const Resize = fluentIcon(Resize16Regular, Resize20Regular);
export const RotateCcw = fluentIcon(ArrowCounterclockwise16Regular, ArrowCounterclockwise20Regular);
export const ScanText = fluentIcon(ScanText16Regular, ScanText20Regular);
export const Search = fluentIcon(Search16Regular, Search20Regular);
export const Send = fluentIcon(Send16Regular, Send20Regular);
export const Settings2 = fluentIcon(Settings16Regular, Settings20Regular);
export const ShieldCheck = fluentIcon(ShieldCheckmark16Regular, ShieldCheckmark20Regular);
export const SlideEdit = fluentIcon(SlideTextEdit16Regular, SlideTextEdit20Regular);
export const Slides = fluentIcon(SlideMultiple16Regular, SlideMultiple20Regular);
export const Sparkles = fluentIcon(Sparkle16Regular, Sparkle20Regular);
export const Square = fluentIcon(Stop16Regular, Stop20Regular);
export const TableAdd = fluentIcon(TableAdd16Regular, TableAdd20Regular);
export const TextFont = fluentIcon(TextFont16Regular, TextFont20Regular);
export const Translate = fluentIcon(Translate16Regular, Translate20Regular);
export const Star = fluentIcon(Star16Regular, Star20Regular);
export const StarFilled = fluentIcon(Star16Filled, Star20Filled);
export const Trash2 = fluentIcon(Delete16Regular, Delete20Regular);
export const Trending = fluentIcon(DataTrending16Regular, DataTrending20Regular);
export const Undo2 = fluentIcon(ArrowUndo16Regular, ArrowUndo20Regular);
export const Upload = fluentIcon(ArrowUpload16Regular, ArrowUpload20Regular);
export const Warning = fluentIcon(Warning16Regular, Warning20Regular);
export const Wifi = fluentIcon(PlugConnected16Regular, PlugConnected20Regular);
export const X = fluentIcon(Dismiss16Regular, Dismiss20Regular);
