import type { Wall } from "#shared/site"
import { FileArt } from "./Art.tsx"
import { Install } from "./Install.tsx"
import { Cells, Letters } from "./Sheet.tsx"

export const End = ({ wall }: { wall: Wall }) => (
  <div className="wall end" data-wall={wall}>
    <Letters />
    <Cells>
      <div className="pick" style={{ gridArea: "2/1/5/7" }}>
        <h2>Write your first sheet.</h2>
      </div>
      <Install area="6/1/8/7" />
      <div className="files" style={{ gridArea: "2/8/9/13" }}>
        <FileArt type="XLSX" color="#0b8a61" />
        <FileArt type="CSV" color="#24362f" />
        <FileArt type="ODS" color="#3f73e0" />
      </div>
    </Cells>
  </div>
)
