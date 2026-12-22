import { Sheet } from "#app/components/Sheet"
import { usePage } from "#app/use-page"

export default function NotFound() {
  usePage("Page not found", "There is no page at this address.")
  return (
    <Sheet
      columns={[1, 6]}
      rows={[2, 5]}
      first={
        <>
          <div className="pick" style={{ gridArea: "2/1/6/7" }}>
            <h1>
              This cell
              <br />
              is empty.
            </h1>
          </div>
          <p className="say" style={{ gridArea: "6/1/8/7" }}>
            There is no page at this address.
          </p>
          <div className="acts" style={{ gridArea: "8/1/10/7" }}>
            <a className="btn" href="/">
              Go to the first sheet
            </a>
          </div>
        </>
      }
    />
  )
}
