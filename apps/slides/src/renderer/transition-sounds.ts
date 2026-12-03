/**
 * PowerPoint's built-in transition sounds, in the order of its Sound list. A
 * deck that carries one names it by its file; the list shows PowerPoint's name
 * for it. The audio itself is PowerPoint's and is not shipped here, so these
 * are read, kept and played from the deck, never offered for a new slide.
 */
const BUILT_IN: ReadonlyArray<readonly [file: string, name: string]> = [
  ['applause.wav', 'Applause'],
  ['arrow.wav', 'Arrow'],
  ['bomb.wav', 'Bomb'],
  ['breeze.wav', 'Breeze'],
  ['camera.wav', 'Camera'],
  ['cashreg.wav', 'Cash Register'],
  ['chimes.wav', 'Chime'],
  ['click.wav', 'Click'],
  ['coin.wav', 'Coin'],
  ['drumroll.wav', 'Drum Roll'],
  ['explode.wav', 'Explosion'],
  ['hammer.wav', 'Hammer'],
  ['laser.wav', 'Laser'],
  ['push.wav', 'Push'],
  ['suction.wav', 'Suction'],
  ['type.wav', 'Typewriter'],
  ['voltage.wav', 'Voltage'],
  ['whoosh.wav', 'Whoosh'],
  ['wind.wav', 'Wind'],
]

const NAME_OF = new Map(BUILT_IN)

/** The name the Sound list shows for a sound the deck carries. */
export function transitionSoundLabel(fileName: string): string {
  return NAME_OF.get(fileName.toLowerCase()) ?? fileName
}
