/** A step the editor will not take, with the reason for the user. Nothing is written. */
export class RefusedEdit extends Error {
  constructor(message: string) {
    super(message);
    this.name = "RefusedEdit";
  }
}
