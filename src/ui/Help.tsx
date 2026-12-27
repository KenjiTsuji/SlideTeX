import { ExternalLink, Monitor, Download, Keyboard, MousePointer2 } from 'lucide-react'
import { Dialog } from './Controls'

export const repo = 'https://github.com/KenjiTsuji/SlideTeX'
const installer = 'https://kenjitsuji.github.io/SlideTeX/SlideTeX-Addin.zip'
export function Help({
  install,
  close,
  office,
  shortcut,
}: {
  install: boolean
  close: () => void
  office: boolean
  shortcut: string
}) {
  return (
    <Dialog title={install ? 'Use in PowerPoint' : 'SlideTeX help'} close={close}>
      <div className="help">
        {install ? (
          <>
            <p>Write and edit equations in PowerPoint on Windows and Mac.</p>
            <section>
              <h3>
                <Monitor />
                Add SlideTeX to the ribbon
              </h3>
              <ol>
                <li>
                  Download the add-in, extract the ZIP and follow the{' '}
                  <a
                    target="_blank"
                    rel="noopener noreferrer"
                    href={repo + '/blob/main/docs/INSTALL.md'}
                  >
                    setup guide
                  </a>{' '}
                  for your system.
                </li>
                <li>
                  Open <strong>Home → SlideTeX</strong>, type your LaTeX and choose{' '}
                  <strong>Insert equation</strong>.
                </li>
                <li>
                  Select a SlideTeX equation to load its source. Make your changes and choose{' '}
                  <strong>Update equation</strong>.
                </li>
              </ol>
              <a
                className="button primary"
                target="_blank"
                rel="noopener noreferrer"
                href={installer}
              >
                <Download /> Download add-in
              </a>
            </section>
            <section>
              <h3>
                <Download />
                Try it without the add-in
              </h3>
              <p>
                Choose <strong>Save as PowerPoint</strong> for a single slide. To edit an existing
                presentation, choose <strong>Open</strong>, select the slide or equation and use{' '}
                <strong>Save a copy</strong>.
              </p>
            </section>
          </>
        ) : (
          <>
            <section>
              <h3>
                <Keyboard />
                Typing and shortcuts
              </h3>
              <p>
                Type a math expression directly. You can also paste LaTeX wrapped in{' '}
                <code>{'\\[ … \\]'}</code> or <code>$$ … $$</code>.
              </p>
              <dl>
                <dt>
                  <kbd>{shortcut}</kbd>
                </dt>
                <dd>{office ? 'Insert or update an equation' : 'Save as PowerPoint'}</dd>
                <dt>
                  <kbd>Tab</kbd>
                </dt>
                <dd>Accept a suggestion or jump to the next field</dd>
                <dt>
                  <kbd>Shift + Tab</kbd>
                </dt>
                <dd>Go to the previous field</dd>
                <dt>
                  <kbd>Esc</kbd>
                </dt>
                <dd>Close suggestions or a dialog</dd>
              </dl>
            </section>
            <section>
              <h3>
                <MousePointer2 />
                Edit an equation
              </h3>
              <p>
                {office
                  ? 'Select one SlideTeX equation on your slide. Its source appears here. Choose Update equation to apply your changes. Drafts stay in the pane while it is open. If the selection looks out of date, choose Reload selection.'
                  : 'Choose Open and select a .pptx file. Pick a SlideTeX equation or choose Add equation on a slide. Save a copy applies the current edit and downloads the entire presentation. The slide number lets you switch between slides.'}
              </p>
              <p>
                Keep the .pptx file to edit the equation later. Copied images and exported PNG or
                SVG files do not include the editable source.
              </p>
            </section>
            <section>
              <h3>Supported math and privacy</h3>
              <p>
                SlideTeX uses MathJax for AMS math, matrices, colors, chemical formulas and local
                macros. Full LaTeX documents and TikZ are unsupported.
              </p>
              <p>
                Equations render on this device. History and favorites use local storage. Anyone
                with the presentation can read the LaTeX saved in the shape.
              </p>
            </section>
          </>
        )}
        <a className="external-link" target="_blank" rel="noopener noreferrer" href={repo}>
          View on GitHub <ExternalLink />
        </a>
      </div>
    </Dialog>
  )
}
