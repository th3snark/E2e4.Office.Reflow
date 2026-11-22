namespace E2e4.Office.Reflow.Examples;

/// <summary>
/// Plausible paragraphs on a topic, made from a pool of sentences in a fixed order (no randomness), so that the examples come out the same
/// every time they are made.
/// </summary>
internal sealed class Prose(params string[] sentences)
{
    private int _next;

    /// <summary>The next paragraph: five sentences from the pool.</summary>
    public string Next()
    {
        string[] chosen = new string[5];
        for (int i = 0; i < chosen.Length; i++)
        {
            //In order round the pool: every sentence is used before any comes round again, and none twice in a paragraph.
            chosen[i] = sentences[_next % sentences.Length];
            _next++;
        }
        return string.Join(" ", chosen);
    }

    public static Prose Logistics { get; } = new(
        "Volumes through the northern hubs rose steadily through the year, helped by two new contracts in cold-chain distribution.",
        "The fleet replacement programme continued, with forty-two older tractor units retired and replaced by low-emission vehicles.",
        "Average dwell time at the Riverside terminal fell from 31 hours to 24 hours after the new yard management system went live.",
        "Customer retention remained above 94 per cent, and three of our five largest customers extended their agreements.",
        "Fuel costs were higher in the first half but eased in the autumn, and hedging limited the effect on margins.",
        "We opened a cross-dock facility at Eastgate, which now handles a fifth of our parcel volumes.",
        "Safety performance improved again, with lost-time incidents down by a third on the previous year.",
        "Staff turnover in the warehouses fell after the introduction of the new shift patterns and the apprenticeship scheme.",
        "Digital booking now accounts for most of our small-business orders, and the customer portal had its busiest year.",
        "Capital expenditure was concentrated on the fleet, the Eastgate facility and the warehouse management upgrade.",
        "The board kept the dividend policy under review and proposes a final dividend in line with the previous year.",
        "Our sustainability targets for 2030 remain on track, and the solar installations at two depots are now generating.",
        "Port congestion eased during the year, although delays at peak periods still affected some import flows.",
        "We continued to invest in training, with every driver completing the updated defensive driving course.",
        "Working capital was well controlled, and the average time to collect receivables fell by four days.",
        "Demand from online retailers was softer than forecast, but grocery and healthcare volumes more than made up the difference.",
        "The integration of the acquired courier business is complete, and its systems now run on the group platform.",
        "We expect the coming year to bring further growth in contract logistics, where our pipeline is the strongest it has been.");

    public static Prose Product { get; } = new(
        "The hub reports readings every sixty seconds by default, and the interval can be changed from the settings page.",
        "Each sensor pairs with the hub over the 868 MHz radio link and needs no wiring apart from its own battery.",
        "If a sensor stops reporting, the hub marks it as offline after three missed intervals and sends a notification.",
        "Firmware updates are downloaded automatically overnight and installed when no alarms are active.",
        "The status light on the front of the hub shows green when it is connected, amber while it is starting, and red when it needs attention.",
        "Readings are kept on the hub for thirty days, so short interruptions to the internet connection lose no data.",
        "Alarm thresholds can be set separately for each sensor, with a delay to avoid alarms from brief spikes.",
        "The mounting bracket fits a standard electrical back box, or can be fixed directly to a wall with the screws supplied.",
        "Keep the hub at least one metre from large metal objects, which can reduce the range of the radio link.",
        "The administrator account can invite other users and choose which sites and sensors each of them can see.",
        "Exported data is in comma-separated format, with one row for each reading and the sensor's name in the first column.",
        "When batteries are low, the sensor's icon changes colour about four weeks before it stops working.",
        "The hub draws less than two watts, so it can run for several hours from the optional backup battery.",
        "A factory reset clears every pairing and setting, so record your configuration before you begin.",
        "Calibration offsets are stored on the sensor itself, so a sensor keeps them when it is moved to another hub.");

    public static Prose Legal { get; } = new(
        "The Supplier shall perform the Services with reasonable skill and care and in accordance with Good Industry Practice.",
        "Each party shall comply with all applicable laws and regulations in connection with the performance of its obligations.",
        "The Customer shall provide the Supplier with access to its premises and systems as reasonably required to deliver the Services.",
        "Any change to the scope of the Services shall be agreed in writing in accordance with the Change Control Procedure.",
        "The Supplier shall maintain the Service Levels and report its performance against them each month.",
        "Neither party shall be liable for any failure or delay caused by an event beyond its reasonable control.",
        "All Intellectual Property Rights in the Deliverables shall vest in the Customer on payment of the relevant Charges.",
        "Each party shall keep the other party's Confidential Information confidential and use it only for the purposes of this Agreement.",
        "The Charges are exclusive of value added tax, which the Customer shall pay at the applicable rate.",
        "Invoices shall be paid within thirty days of receipt, save for any amount disputed in good faith.",
        "Either party may terminate this Agreement on written notice if the other commits a material breach that is not remedied within thirty days.",
        "On termination, the Supplier shall co-operate with the Customer to ensure an orderly transfer of the Services.",
        "No variation of this Agreement shall be effective unless it is in writing and signed by both parties.",
        "This Agreement and any dispute arising from it shall be governed by the law of England and Wales.");

    public static Prose Survey { get; } = new(
        "The survey covered forty-one kilometres of coastline between the river mouth and the northern headland.",
        "Profiles were measured at two-hundred-metre intervals using real-time kinematic positioning and a drone-mounted lidar.",
        "Compared with the 2021 baseline, the mean cliff-top position retreated by 0.8 metres, with the largest losses near the old quarry.",
        "Beach volumes recovered over the summer but fell sharply after the October storms.",
        "Sediment samples showed a coarsening of the upper beach, consistent with the loss of finer material offshore.",
        "The rock armour installed in 2019 has performed as designed, with no measurable retreat behind it.",
        "Groundwater seepage remains the main driver of failures in the softer clay cliffs to the south.",
        "Monitoring stations recorded the highest still-water level since records began, during the storm on 14 October.",
        "Local residents reported two minor landslips, both of which were confirmed by the survey team.",
        "The results support continued monitoring at the current frequency, with additional surveys after major storms.",
        "Uncertainty in the lidar elevations is estimated at plus or minus four centimetres for open ground.",
        "Vegetation cover on the dunes increased by eleven per cent, helped by the fencing installed in the spring.",
        "The data set has been deposited with the regional coastal observatory under an open licence.",
        "Further work is needed to understand the interaction between beach levels and cliff-foot erosion.");

    public static Prose Community { get; } = new(
        "Volunteers planted more than three hundred trees along the river path over two weekends in March.",
        "The library's new opening hours start next month, with late evenings on Tuesdays and Thursdays.",
        "Thank you to everyone who came to the summer fair, which raised enough to resurface the play area.",
        "The repair café meets on the first Saturday of every month in the church hall, from ten until one.",
        "Our youth football teams had their best season yet, and the under-twelves reached the county final.",
        "The community bus now runs to the hospital twice a week, and bookings can be made by phone.",
        "Residents are invited to comment on the plans for the old station building before the end of the month.",
        "The allotment society has a waiting list again, so please let them know if you can no longer tend your plot.",
        "Our thanks go to the local businesses who sponsored the festive lights this winter.",
        "The history group is collecting photographs of the high street from before 1970 for its next exhibition.",
        "Please remember that the recycling collection moves to Wednesdays from the start of next month.",
        "The walking group welcomes new members of all abilities, and meets by the war memorial at nine on Sundays.");
}
