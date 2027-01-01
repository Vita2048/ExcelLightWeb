import { RibbonGlyph } from '../shell/RibbonFlyout';

export interface ReviewCommentsRibbonProps {
  readonly activeHasComment: boolean;
  readonly selectionHasComment: boolean;
  readonly sheetHasComments: boolean;
  readonly showAllComments: boolean;
  readonly onNewOrEditComment: () => void;
  readonly onDeleteComment: () => void;
  readonly onPreviousComment: () => void;
  readonly onNextComment: () => void;
  readonly onToggleCommentVisible: () => void;
  readonly onToggleShowAllComments: () => void;
  readonly editDisabled?: boolean;
  readonly disabled?: boolean;
}

export function ReviewCommentsRibbon({
  activeHasComment,
  selectionHasComment,
  sheetHasComments,
  showAllComments,
  onNewOrEditComment,
  onDeleteComment,
  onPreviousComment,
  onNextComment,
  onToggleCommentVisible,
  onToggleShowAllComments,
  editDisabled = false,
  disabled = false,
}: ReviewCommentsRibbonProps) {
  return (
    <fieldset className="comments-ribbon" disabled={disabled}>
      <legend>Comments</legend>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        title={activeHasComment ? 'Edit Comment (Shift+F2)' : 'New Comment (Shift+F2)'}
        disabled={editDisabled}
        onClick={onNewOrEditComment}
      >
        <RibbonGlyph name={activeHasComment ? 'Edit Comment' : 'New Comment'} size={30} />
        {activeHasComment ? <>Edit<br />Comment</> : <>New<br />Comment</>}
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        disabled={!selectionHasComment || editDisabled}
        onClick={onDeleteComment}
      >
        <RibbonGlyph name="Delete Comment" size={30} />
        Delete
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        disabled={!sheetHasComments}
        onClick={onPreviousComment}
      >
        <RibbonGlyph name="Previous Comment" size={30} />
        Previous
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        disabled={!sheetHasComments}
        onClick={onNextComment}
      >
        <RibbonGlyph name="Next Comment" size={30} />
        Next
      </button>
      <div className="ribbon-stack">
        <button
          type="button"
          className="ribbon-command"
          disabled={!activeHasComment}
          onClick={onToggleCommentVisible}
        >
          <RibbonGlyph name="Show/Hide Comment" />
          Show/Hide Comment
        </button>
        <button
          type="button"
          className="ribbon-command"
          aria-pressed={showAllComments}
          onClick={onToggleShowAllComments}
        >
          <RibbonGlyph name="Show All Comments" />
          Show All Comments
        </button>
      </div>
    </fieldset>
  );
}
