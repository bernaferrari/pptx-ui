# 0014. Ordered reveals belong to a semantic slide

A slide may declare `reveals={[["forecast"], ["answer", "caption"]]}`. Each nonempty step names explicitly identified objects on that slide. A click reveals every target in the step. Layout measures the final composition once. The native PowerPoint profile writes click timing against the emitted shape IDs. Portable and safe profiles write one editable slide per visible state, including the opening state. HTML previews show those same states. Repeated objects retain their positions.

Keep authored slide IDs, notes and revisions in the source tree. Physical preview and export frames can multiply without changing the source. Reject ambiguous, missing or overlapping reveal targets. Automated table pagination and reveals on the same slide require the author to choose explicit page boundaries.

The public review demo compiles its source locally in the browser. The browser and Node entries share drawing and layout code. File access and native image conversion remain in the Node adapter.
