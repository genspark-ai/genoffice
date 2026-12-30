# Narrating a deck

A narrated deck is a talk: each slide has a script, the sentences a presenter says while
it is on screen, and each sentence may name the element it is about. Voiced, the script
becomes the slide's narration audio, its captions, and the moments its elements come in
or are pointed at. The app's "Generate narration" writes by the rules below; an agent
writing the script itself follows the same ones.

## Steps

1. Read the deck: `genoffice slides read deck.pptx` gives each slide's elements with
   their ids and text, and its speaker notes. `genoffice slides render` shows a page
   when the reading order is not clear from the text.
2. Decide the talk before writing a sentence: who listens (see Occasion), how long it
   runs (see Length), and its plan (see Planning the talk).
3. Write one `setNarrationScript` op per slide (`genoffice guide slides setNarrationScript`
   for the fields) and apply them with `genoffice slides apply`. Give every op the
   tone the plan chose as `tone`. The speaker notes are
   the presenter's own: write from them, and leave them as they are. Where they already
   are the talk word for word, `slides narrate --from-notes` reads them as written.
4. Voice it: `genoffice slides narrate deck.pptx` (`--dry-run` lists what would be
   voiced, `--voices` the voices, `--srt` writes the captions). A later run voices only
   the sentences that changed. `--voice own-voice` speaks in the user's own voice, when
   they asked for it and have recorded one.
5. Check the result: every slide that is not hidden has a script, no sentence repeats
   the one before it, and the times `--dry-run` reports add up to the length asked for.

## Planning the talk

{{narration_thread}}

## Writing

{{narration_writing}}

## Writing for the voice

{{narration_speaking}}

- Give `language` on every script: the code of the language it is written in (`en`,
  `zh`, `ja`, `fr`). The voice goes by it; in a script that states English, a word
  with an accent (café) is read as a word, not spelled out.

## Linking a sentence to what it is about

{{narration_linking}}

- An element inside a group is named with `group`, the top-level group it belongs to.

## Pacing

{{narration_pacing}}

## Occasion

{{narration_occasions}}

## Length

With a length asked for, the first; with none, the second.

{{narration_length}}
